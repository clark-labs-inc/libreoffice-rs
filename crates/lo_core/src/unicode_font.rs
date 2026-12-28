//! Unicode font discovery, complex-script selection, subsetting, and PDF CID
//! font metadata.

use std::collections::{BTreeMap, BTreeSet};
use std::sync::OnceLock;

use fontdb::Database;
use skrifa::instance::{LocationRef, Size};
use skrifa::{FontRef, GlyphId, MetadataProvider, Tag};
use subsetter::{subset, GlyphRemapper};

use crate::text_shaping::is_complex_script_char;
use crate::{LoError, Result};

const FONT_OVERRIDE_ENV: &str = "LIBREOFFICE_PURE_UNICODE_FONT";

/// A host font face chosen for shaping and subsetting a PDF document.
pub(crate) struct SelectedFontFace {
    pub(crate) data: Vec<u8>,
    pub(crate) face_index: u32,
    pub(crate) post_script_name: String,
    pub(crate) units_per_em: u16,
    pub(crate) harf_font: harfrust::Font,
    covered_chars: BTreeSet<char>,
}

impl SelectedFontFace {
    pub(crate) fn covers(&self, ch: char) -> bool {
        if self.covered_chars.contains(&ch) {
            return true;
        }
        let Ok(parsed) = FontRef::from_index(&self.data, self.face_index) else {
            return false;
        };
        parsed
            .charmap()
            .map(ch)
            .map(|gid| gid.to_u32())
            .is_some_and(|raw| raw != 0 && u16::try_from(raw).is_ok())
    }

    pub(crate) fn nominal_glyph_and_advance_1000(&self, ch: char) -> Option<(u16, f32)> {
        let parsed = FontRef::from_index(&self.data, self.face_index).ok()?;
        let gid = parsed.charmap().map(ch)?;
        let raw = gid.to_u32();
        if raw == 0 {
            return None;
        }
        let old_gid = u16::try_from(raw).ok()?;
        let glyph_metrics = parsed.glyph_metrics(Size::unscaled(), LocationRef::default());
        let adv = glyph_metrics
            .advance_width(GlyphId::new(raw))
            .unwrap_or(f32::from(self.units_per_em));
        let adv_1000 = adv * 1000.0 / f32::from(self.units_per_em.max(1));
        Some((old_gid, adv_1000))
    }
}

pub(crate) struct EmbeddedUnicodeFont {
    pub(crate) base_name: String,
    pub(crate) bytes: Vec<u8>,
    pub(crate) is_true_type: bool,
    pub(crate) widths: Vec<u16>,
    pub(crate) ascent: i16,
    pub(crate) descent: i16,
    pub(crate) bbox: (i16, i16, i16, i16),
    pub(crate) italic_angle: f32,
    pub(crate) gid_to_cid: BTreeMap<u16, u16>,
    pub(crate) cid_to_unicode: BTreeMap<u16, String>,
}

impl EmbeddedUnicodeFont {
    pub(crate) fn remap_gid(&self, old_gid: u16) -> Option<u16> {
        self.gid_to_cid.get(&old_gid).copied()
    }

    pub(crate) fn width_1000_for_cid(&self, cid: u16) -> f32 {
        self.widths
            .get(cid as usize)
            .copied()
            .map(f32::from)
            .unwrap_or(500.0)
    }

    pub(crate) fn widths_array(&self) -> String {
        self.widths
            .iter()
            .map(u16::to_string)
            .collect::<Vec<_>>()
            .join(" ")
    }

    pub(crate) fn to_unicode_cmap(&self) -> Vec<u8> {
        let mappings = self
            .cid_to_unicode
            .iter()
            .filter(|(_, text)| !text.is_empty())
            .collect::<Vec<_>>();

        let mut cmap = String::from(
            "/CIDInit /ProcSet findresource begin\n\
             12 dict begin\n\
             begincmap\n\
             /CIDSystemInfo << /Registry (Adobe) /Ordering (UCS) /Supplement 0 >> def\n\
             /CMapName /LOUnicode def\n\
             /CMapType 2 def\n\
             1 begincodespacerange\n\
             <0000> <FFFF>\n\
             endcodespacerange\n",
        );
        for chunk in mappings.chunks(100) {
            cmap.push_str(&format!("{} beginbfchar\n", chunk.len()));
            for (cid, text) in chunk {
                cmap.push_str(&format!("<{cid:04X}> <{}>\n", utf16be_hex_str(text)));
            }
            cmap.push_str("endbfchar\n");
        }
        cmap.push_str("endcmap\nCMapName currentdict /CMap defineresource pop\nend\nend\n");
        cmap.into_bytes()
    }
}

/// Returns true when an uncovered codepoint is a non-alphanumeric symbol or
/// emoji (outside Private Use Areas) that can be safely omitted if no vector
/// outline font on the host provides a glyph for it.
pub(crate) fn is_skippable_missing_symbol(ch: char) -> bool {
    let cp = ch as u32;
    let is_pua = (0xE000..=0xF8FF).contains(&cp)
        || (0xF0000..=0xFFFFD).contains(&cp)
        || (0x100000..=0x10FFFD).contains(&cp);
    !ch.is_alphanumeric() && !is_pua
}

fn system_font_database() -> &'static Database {
    static SYSTEM_DB: OnceLock<Database> = OnceLock::new();
    SYSTEM_DB.get_or_init(|| {
        let mut db = Database::new();
        db.load_system_fonts();
        db
    })
}

/// Select a minimal ordered set of host font faces covering all required
/// Unicode characters in `chars`, prioritizing faces with OpenType `GSUB` or
/// AAT `morx` shaping tables when complex scripts (Arabic, Pashto, Persian,
/// Urdu, Hebrew, Indic, Thai) are present.
pub(crate) fn select_font_faces(chars: &BTreeSet<char>) -> Result<Vec<SelectedFontFace>> {
    let owned_override_db;
    let database: &Database = if let Some(paths) = std::env::var_os(FONT_OVERRIDE_ENV) {
        let mut db = Database::new();
        for path in std::env::split_paths(&paths) {
            db.load_font_file(&path).map_err(|error| {
                LoError::Io(format!(
                    "loading Unicode PDF font {}: {error}",
                    path.display()
                ))
            })?;
        }
        owned_override_db = db;
        &owned_override_db
    } else {
        system_font_database()
    };

    let mut candidates = database
        .faces()
        .filter(|face| !is_placeholder_font(face))
        .collect::<Vec<_>>();
    candidates.sort_by_key(|face| std::cmp::Reverse(font_preference(face, false)));

    let mut remaining = chars.clone();
    let mut selected = Vec::new();
    while !remaining.is_empty() {
        let has_complex = remaining.iter().any(|&ch| is_complex_script_char(ch));
        let mut ranked = Vec::new();
        for face in &candidates {
            let info = database.with_face_data(face.id, |data, index| {
                let parsed = FontRef::from_index(data, index).ok()?;
                if !has_vector_outlines(&parsed) {
                    return None;
                }
                let covered = covered_chars(&parsed, &remaining);
                if covered.is_empty() {
                    return None;
                }
                let has_shaping = has_shaping_tables(&parsed);
                let complex_covered = covered
                    .iter()
                    .filter(|&&ch| is_complex_script_char(ch))
                    .count();
                Some((covered, has_shaping, complex_covered))
            });
            if let Some(Some((covered, has_shaping, complex_covered))) = info {
                ranked.push((*face, covered, has_shaping, complex_covered));
            }
        }

        ranked.sort_by(
            |(l_face, l_cov, l_shape, l_complex), (r_face, r_cov, r_shape, r_complex)| {
                if has_complex {
                    // For complex scripts (Arabic/Pashto/Hebrew/Indic), strongly
                    // prefer fonts that BOTH cover complex characters AND carry
                    // GSUB/morx shaping tables so Arial Unicode (no Arabic GSUB)
                    // never beats Noto Naskh Arabic / Geeza Pro / Arial / DejaVu.
                    let l_shaped_complex = if *l_shape { *l_complex } else { 0 };
                    let r_shaped_complex = if *r_shape { *r_complex } else { 0 };
                    r_shaped_complex
                        .cmp(&l_shaped_complex)
                        .then_with(|| {
                            font_preference(r_face, true).cmp(&font_preference(l_face, true))
                        })
                        .then_with(|| r_cov.len().cmp(&l_cov.len()))
                } else {
                    r_cov
                        .len()
                        .cmp(&l_cov.len())
                        .then_with(|| {
                            font_preference(r_face, false).cmp(&font_preference(l_face, false))
                        })
                }
            },
        );

        let mut built = None;
        for (face, covered, _, _) in ranked {
            let face_result = database.with_face_data(face.id, |data, index| {
                build_selected_face(data, index, &face.post_script_name, &covered)
            });
            if let Some(Ok(selected_face)) = face_result {
                built = Some((selected_face, covered));
                break;
            }
        }

        let Some((face, covered)) = built else {
            let missing_required = remaining
                .iter()
                .filter(|&&ch| !is_skippable_missing_symbol(ch))
                .copied()
                .collect::<Vec<_>>();
            if missing_required.is_empty() {
                break;
            }
            let sample = missing_required
                .iter()
                .take(8)
                .map(|ch| format!("U+{:04X}", *ch as u32))
                .collect::<Vec<_>>()
                .join(", ");
            return Err(LoError::Unsupported(format!(
                "no installed font can preserve Unicode PDF text; missing {sample}; install Noto Sans CJK and Noto Symbols or set {FONT_OVERRIDE_ENV}"
            )));
        };

        remaining.retain(|ch| !covered.contains(ch));
        selected.push(face);
    }

    Ok(selected)
}

fn build_selected_face(
    data: &[u8],
    face_index: u32,
    post_script_name: &str,
    covered: &BTreeSet<char>,
) -> Result<SelectedFontFace> {
    let parsed = FontRef::from_index(data, face_index)
        .map_err(|_| LoError::Parse("selected Unicode PDF font is malformed".to_string()))?;
    let metrics = parsed.metrics(Size::unscaled(), LocationRef::default());
    if metrics.bounds.is_none() {
        return Err(LoError::Parse(
            "selected Unicode PDF font has no global bounds".to_string(),
        ));
    }
    // Verify the font can be subsetted by smoke-remapping one covered glyph.
    let mut probe = GlyphRemapper::new();
    let charmap = parsed.charmap();
    if let Some(first_gid) = covered
        .iter()
        .filter_map(|&ch| charmap.map(ch))
        .map(|g| g.to_u32())
        .find_map(|raw| u16::try_from(raw).ok().filter(|&g| g != 0))
    {
        probe.remap(first_gid);
        subset(data, face_index, &probe)
            .map_err(|error| LoError::Parse(format!("validating subsetter support: {error}")))?;
    }
    let owned = data.to_vec();
    let harf_font = harfrust::Font::new(owned.clone(), face_index)
        .ok_or_else(|| LoError::Parse("creating HarfRust font from selected face".to_string()))?;
    Ok(SelectedFontFace {
        data: owned,
        face_index,
        post_script_name: post_script_name.to_string(),
        units_per_em: metrics.units_per_em.max(1),
        harf_font,
        covered_chars: covered.clone(),
    })
}

/// Subset a selected host font to the exact set of shaped glyph IDs emitted by
/// HarfRust and build its PDF CIDFont widths and `/ToUnicode` CMap.
pub(crate) fn build_embedded_font_from_gids(
    face: &SelectedFontFace,
    used_gids: &BTreeSet<u16>,
    gid_to_unicode: &BTreeMap<u16, String>,
) -> Result<EmbeddedUnicodeFont> {
    let parsed = FontRef::from_index(&face.data, face.face_index)
        .map_err(|_| LoError::Parse("selected Unicode PDF font is malformed".to_string()))?;
    let metrics = parsed.metrics(Size::unscaled(), LocationRef::default());
    let glyph_metrics = parsed.glyph_metrics(Size::unscaled(), LocationRef::default());

    let mut remapper = GlyphRemapper::new();
    for &old_gid in used_gids {
        remapper.remap(old_gid);
    }

    let units_per_em = metrics.units_per_em.max(1) as u32;
    let widths = remapper
        .remapped_gids()
        .map(|old_gid| {
            let advance = glyph_metrics
                .advance_width(GlyphId::new(old_gid as u32))
                .unwrap_or(units_per_em as f32);
            ((advance as u32 * 1000 + units_per_em / 2) / units_per_em).min(u16::MAX as u32)
                as u16
        })
        .collect::<Vec<_>>();

    let mut gid_to_cid = BTreeMap::new();
    let mut cid_to_unicode = BTreeMap::new();
    for &old_gid in used_gids {
        if let Some(cid) = remapper.get(old_gid) {
            gid_to_cid.insert(old_gid, cid);
            if let Some(text) = gid_to_unicode.get(&old_gid) {
                cid_to_unicode.insert(cid, text.clone());
            }
        }
    }

    let bbox = metrics.bounds.ok_or_else(|| {
        LoError::Parse("selected Unicode PDF font has no global bounds".to_string())
    })?;
    let scale_metric = |value: f32| -> i16 {
        ((value as i32 * 1000) / units_per_em as i32)
            .clamp(i16::MIN as i32, i16::MAX as i32) as i16
    };
    let subset_bytes = subset(&face.data, face.face_index, &remapper)
        .map_err(|error| LoError::Parse(format!("subsetting Unicode PDF font: {error}")))?;
    let is_true_type = !subset_bytes.starts_with(b"OTTO");

    Ok(EmbeddedUnicodeFont {
        base_name: format!("LOUNI+{}", pdf_name(&face.post_script_name)),
        bytes: subset_bytes,
        is_true_type,
        widths,
        ascent: scale_metric(metrics.ascent),
        descent: scale_metric(metrics.descent),
        bbox: (
            scale_metric(bbox.x_min),
            scale_metric(bbox.y_min),
            scale_metric(bbox.x_max),
            scale_metric(bbox.y_max),
        ),
        italic_angle: metrics.italic_angle,
        gid_to_cid,
        cid_to_unicode,
    })
}

fn is_placeholder_font(face: &fontdb::FaceInfo) -> bool {
    face.families
        .iter()
        .map(|(name, _)| name.as_str())
        .chain(std::iter::once(face.post_script_name.as_str()))
        .any(|name| {
            let lower = name.to_ascii_lowercase();
            lower.contains("lastresort") || lower.contains("last resort")
        })
}

fn has_vector_outlines(parsed: &FontRef<'_>) -> bool {
    let has_outlines = parsed.table_data(Tag::new(b"glyf")).is_some()
        || parsed.table_data(Tag::new(b"CFF ")).is_some();
    let is_bitmap_emoji = parsed.table_data(Tag::new(b"CBDT")).is_some()
        || parsed.table_data(Tag::new(b"sbix")).is_some();
    has_outlines && !is_bitmap_emoji
}

fn has_shaping_tables(parsed: &FontRef<'_>) -> bool {
    parsed.table_data(Tag::new(b"GSUB")).is_some()
        || parsed.table_data(Tag::new(b"morx")).is_some()
}

fn covered_chars(parsed: &FontRef<'_>, remaining: &BTreeSet<char>) -> BTreeSet<char> {
    let charmap = parsed.charmap();
    let mut covered = BTreeSet::new();
    for &ch in remaining {
        let Some(glyph) = charmap.map(ch) else {
            continue;
        };
        let raw_gid = glyph.to_u32();
        if raw_gid == 0 {
            continue;
        }
        if u16::try_from(raw_gid).is_ok() {
            covered.insert(ch);
        }
    }
    covered
}

fn font_preference(face: &fontdb::FaceInfo, prefer_complex: bool) -> u16 {
    let names = face
        .families
        .iter()
        .map(|(name, _)| name.to_ascii_lowercase())
        .chain(std::iter::once(face.post_script_name.to_ascii_lowercase()))
        .collect::<Vec<_>>()
        .join(" ");
    let mut base: u16 = 0;
    if prefer_complex {
        for (needle, score) in [
            ("noto naskh arabic", 130),
            ("noto sans arabic", 125),
            ("noto kufi arabic", 120),
            ("geeza pro", 115),
            ("geezapro", 115),
            ("sf arabic", 110),
            ("sfarabic", 110),
            ("damascus", 105),
            ("baghdad", 100),
            ("noto sans hebrew", 115),
            ("noto sans devanagari", 115),
            ("dejavu sans", 95),
            ("arial unicode", 10),
            ("arial", 90),
            ("tahoma", 85),
            ("noto sans", 80),
        ] {
            if names.contains(needle) {
                base = score;
                break;
            }
        }
    }
    if base == 0 {
        for (needle, score) in [
            ("noto sans cjk sc", 100),
            ("noto sans sc", 95),
            ("pingfang sc", 90),
            ("source han sans", 85),
            ("songti sc", 80),
            ("hiragino sans gb", 75),
            ("droid sans fallback", 70),
            ("wenquanyi", 65),
            ("noto sans symbols 2", 55),
            ("notosanssymbols2", 55),
            ("noto sans symbols", 50),
            ("notosanssymbols", 50),
            ("noto sans", 45),
            ("dejavu sans", 40),
            ("liberation sans", 35),
            ("symbola", 30),
        ] {
            if names.contains(needle) {
                base = score;
                break;
            }
        }
    }
    let style_bonus = u16::from(face.style == fontdb::Style::Normal) * 2
        + u16::from(face.weight == fontdb::Weight::NORMAL);
    base * 4 + style_bonus
}

fn pdf_name(value: &str) -> String {
    let clean = value
        .chars()
        .filter(|ch| ch.is_ascii_alphanumeric() || matches!(ch, '-' | '_'))
        .take(32)
        .collect::<String>();
    if clean.is_empty() {
        "UnicodeFont".to_string()
    } else {
        clean
    }
}

pub(crate) fn utf16be_hex_str(text: &str) -> String {
    let mut out = String::with_capacity(text.len() * 4);
    let mut units = [0u16; 2];
    for ch in text.chars() {
        for unit in ch.encode_utf16(&mut units) {
            out.push_str(&format!("{unit:04X}"));
        }
    }
    out
}
