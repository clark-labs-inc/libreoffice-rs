//! Unicode font discovery, subsetting, and PDF CID font metadata.

use std::collections::{BTreeMap, BTreeSet};
use std::sync::OnceLock;

use fontdb::Database;
use skrifa::instance::{LocationRef, Size};
use skrifa::{FontRef, GlyphId, MetadataProvider, Tag};
use subsetter::{subset, GlyphRemapper};

use crate::{LoError, Result};

const FONT_OVERRIDE_ENV: &str = "LIBREOFFICE_PURE_UNICODE_FONT";

pub(crate) struct EmbeddedUnicodeFont {
    pub(crate) base_name: String,
    pub(crate) bytes: Vec<u8>,
    pub(crate) is_true_type: bool,
    pub(crate) widths: Vec<u16>,
    pub(crate) ascent: i16,
    pub(crate) descent: i16,
    pub(crate) bbox: (i16, i16, i16, i16),
    pub(crate) italic_angle: f32,
    pub(crate) char_to_cid: BTreeMap<char, u16>,
}

impl EmbeddedUnicodeFont {
    pub(crate) fn encode_hex(&self, text: &str) -> Result<String> {
        let mut out = String::with_capacity(text.chars().count() * 4 + 2);
        out.push('<');
        for ch in text.chars() {
            let cid = self.char_to_cid.get(&ch).ok_or_else(|| {
                LoError::Unsupported(format!(
                    "Unicode PDF font does not contain U+{:04X}",
                    ch as u32
                ))
            })?;
            out.push_str(&format!("{cid:04X}"));
        }
        out.push('>');
        Ok(out)
    }

    pub(crate) fn widths_array(&self) -> String {
        self.widths
            .iter()
            .map(u16::to_string)
            .collect::<Vec<_>>()
            .join(" ")
    }

    pub(crate) fn to_unicode_cmap(&self) -> Vec<u8> {
        let mut mappings = self
            .char_to_cid
            .iter()
            .map(|(ch, cid)| (*cid, *ch))
            .collect::<Vec<_>>();
        mappings.sort_by_key(|(cid, _)| *cid);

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
            for (cid, ch) in chunk {
                cmap.push_str(&format!("<{cid:04X}> <{}>\n", utf16be_hex(*ch)));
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

pub(crate) fn build_unicode_fonts(chars: &BTreeSet<char>) -> Result<Vec<EmbeddedUnicodeFont>> {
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
    candidates.sort_by_key(|face| std::cmp::Reverse(font_preference(face)));

    let mut remaining = chars.clone();
    let mut fonts = Vec::new();
    while !remaining.is_empty() {
        let mut ranked = Vec::new();
        for face in &candidates {
            let covered = database
                .with_face_data(face.id, |data, index| {
                    FontRef::from_index(data, index)
                        .ok()
                        .filter(has_vector_outlines)
                        .map(|parsed| covered_unique_chars(&parsed, &remaining))
                        .unwrap_or_default()
                })
                .unwrap_or_default();
            if !covered.is_empty() {
                let full_match = covered.len() == remaining.len();
                ranked.push((*face, covered));
                if full_match {
                    break;
                }
            }
        }
        ranked.sort_by(|(left_face, left_chars), (right_face, right_chars)| {
            right_chars
                .len()
                .cmp(&left_chars.len())
                .then_with(|| font_preference(right_face).cmp(&font_preference(left_face)))
        });

        let mut built = None;
        for (face, covered) in ranked {
            let result = database
                .with_face_data(face.id, |data, index| {
                    build_from_face(data, index, &face.post_script_name, &covered)
                })
                .ok_or_else(|| LoError::Io("reading selected Unicode PDF font".to_string()));
            if let Ok(Ok(font)) = result {
                built = Some((font, covered));
                break;
            }
        }

        let Some((font, covered)) = built else {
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
        fonts.push(font);
    }
    Ok(fonts)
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

fn covered_unique_chars(parsed: &FontRef<'_>, remaining: &BTreeSet<char>) -> BTreeSet<char> {
    let charmap = parsed.charmap();
    let mut used_gids = BTreeSet::new();
    let mut covered = BTreeSet::new();
    for &ch in remaining {
        let Some(glyph) = charmap.map(ch) else {
            continue;
        };
        let raw_gid = glyph.to_u32();
        if raw_gid == 0 {
            continue;
        }
        let Ok(old_gid) = u16::try_from(raw_gid) else {
            continue;
        };
        if used_gids.insert(old_gid) {
            covered.insert(ch);
        }
    }
    covered
}

fn build_from_face(
    data: &[u8],
    face_index: u32,
    post_script_name: &str,
    chars: &BTreeSet<char>,
) -> Result<EmbeddedUnicodeFont> {
    let face = FontRef::from_index(data, face_index)
        .map_err(|_| LoError::Parse("selected Unicode PDF font is malformed".to_string()))?;
    let charmap = face.charmap();
    let metrics = face.metrics(Size::unscaled(), LocationRef::default());
    let glyph_metrics = face.glyph_metrics(Size::unscaled(), LocationRef::default());
    let mut remapper = GlyphRemapper::new();
    let mut old_glyphs = BTreeMap::new();
    for ch in chars {
        let glyph = charmap.map(*ch).ok_or_else(|| {
            LoError::Unsupported(format!(
                "selected Unicode PDF font is missing U+{:04X}",
                *ch as u32
            ))
        })?;
        let old_gid = u16::try_from(glyph.to_u32()).map_err(|_| {
            LoError::Unsupported("Unicode PDF glyph exceeds the CID range".to_string())
        })?;
        if let Some(previous) = old_glyphs.insert(old_gid, *ch) {
            if previous != *ch {
                return Err(LoError::Unsupported(format!(
                    "Unicode PDF font aliases U+{:04X} and U+{:04X} to one glyph",
                    previous as u32, *ch as u32
                )));
            }
        }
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
    let mut char_to_cid = BTreeMap::new();
    for ch in chars {
        let old_gid = u16::try_from(charmap.map(*ch).expect("coverage checked").to_u32())
            .expect("CID range checked");
        char_to_cid.insert(*ch, remapper.get(old_gid).expect("glyph remapped"));
    }
    let bbox = metrics.bounds.ok_or_else(|| {
        LoError::Parse("selected Unicode PDF font has no global bounds".to_string())
    })?;
    let scale_metric = |value: f32| -> i16 {
        ((value as i32 * 1000) / units_per_em as i32)
            .clamp(i16::MIN as i32, i16::MAX as i32) as i16
    };
    let subset = subset(data, face_index, &remapper)
        .map_err(|error| LoError::Parse(format!("subsetting Unicode PDF font: {error}")))?;
    let is_true_type = !subset.starts_with(b"OTTO");

    Ok(EmbeddedUnicodeFont {
        base_name: format!("LOUNI+{}", pdf_name(post_script_name)),
        bytes: subset,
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
        char_to_cid,
    })
}

fn font_preference(face: &fontdb::FaceInfo) -> u16 {
    let names = face
        .families
        .iter()
        .map(|(name, _)| name.to_ascii_lowercase())
        .chain(std::iter::once(face.post_script_name.to_ascii_lowercase()))
        .collect::<Vec<_>>()
        .join(" ");
    let mut base: u16 = 0;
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

fn utf16be_hex(ch: char) -> String {
    let mut units = [0u16; 2];
    ch.encode_utf16(&mut units)
        .iter()
        .map(|unit| format!("{unit:04X}"))
        .collect()
}
