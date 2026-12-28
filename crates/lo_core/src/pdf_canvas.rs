//! Multi-page PDF canvas built on top of [`crate::pdf::pdf_from_objects`].
//!
//! This layer is still intentionally small, but it now exposes the
//! primitives needed by Clark's visual Writer/Impress verification path:
//! colored text, filled/stroked rectangles, ellipses, line width, and a
//! larger set of base fonts.

use std::collections::{BTreeMap, BTreeSet};

use crate::pdf::pdf_from_binary_objects;
use crate::pdf::{pdf_can_encode_win_ansi, pdf_escape_win_ansi, pdf_text_string};
use crate::text_shaping::{
    measure_win_ansi_width, shape_line, ShapedLine, ShapedRun,
};
use crate::unicode_font::{
    build_embedded_font_from_gids, select_font_faces, utf16be_hex_str, EmbeddedUnicodeFont,
};
use crate::{LoError, Result};

/// Horizontal alignment relative to the anchor `x` coordinate passed to
/// [`PdfPage::text_aligned_rgb`].
#[derive(Clone, Copy, Debug, Default, PartialEq, Eq)]
pub enum PdfTextAlign {
    /// `anchor_x` is the left edge of the rendered text.
    #[default]
    Left,
    /// `anchor_x` is the horizontal center of the rendered text.
    Center,
    /// `anchor_x` is the right edge of the rendered text.
    Right,
}

#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub enum PdfFont {
    Helvetica,
    HelveticaBold,
    HelveticaOblique,
    HelveticaBoldOblique,
    Courier,
    TimesRoman,
    TimesBold,
    TimesItalic,
    TimesBoldItalic,
}

impl PdfFont {
    fn resource_name(self) -> &'static str {
        match self {
            Self::Helvetica => "F1",
            Self::HelveticaBold => "F2",
            Self::HelveticaOblique => "F3",
            Self::Courier => "F4",
            Self::TimesRoman => "F5",
            Self::TimesBold => "F6",
            Self::TimesItalic => "F7",
            Self::HelveticaBoldOblique => "F8",
            Self::TimesBoldItalic => "F9",
        }
    }

    fn base_font(self) -> &'static str {
        match self {
            Self::Helvetica => "Helvetica",
            Self::HelveticaBold => "Helvetica-Bold",
            Self::HelveticaOblique => "Helvetica-Oblique",
            Self::Courier => "Courier",
            Self::TimesRoman => "Times-Roman",
            Self::TimesBold => "Times-Bold",
            Self::TimesItalic => "Times-Italic",
            Self::HelveticaBoldOblique => "Helvetica-BoldOblique",
            Self::TimesBoldItalic => "Times-BoldItalic",
        }
    }

    pub(crate) fn is_bold(self) -> bool {
        matches!(
            self,
            Self::HelveticaBold
                | Self::HelveticaBoldOblique
                | Self::TimesBold
                | Self::TimesBoldItalic
        )
    }

    fn is_italic(self) -> bool {
        matches!(
            self,
            Self::HelveticaOblique
                | Self::HelveticaBoldOblique
                | Self::TimesItalic
                | Self::TimesBoldItalic
        )
    }
}

#[derive(Clone, Debug)]
pub struct PdfPage {
    pub width: f32,
    pub height: f32,
    commands: String,
    unicode_texts: Vec<UnicodeText>,
    links: Vec<PdfLink>,
    tags: Vec<PdfTag>,
}

#[derive(Clone, Debug)]
struct UnicodeText {
    text: String,
    anchor_x: f32,
    y: f32,
    size: f32,
    shear: f32,
    align: PdfTextAlign,
    rtl_hint: Option<bool>,
}

impl PdfPage {
    pub fn new(width: f32, height: f32) -> Self {
        Self {
            width,
            height,
            commands: String::new(),
            unicode_texts: Vec::new(),
            links: Vec::new(),
            tags: Vec::new(),
        }
    }

    pub fn text(&mut self, x: f32, y: f32, size: f32, font: PdfFont, text: &str) {
        self.text_rgb(x, y, size, font, text, 0.0, 0.0, 0.0);
    }

    pub fn text_rgb(
        &mut self,
        x: f32,
        y: f32,
        size: f32,
        font: PdfFont,
        text: &str,
        r: f32,
        g: f32,
        b: f32,
    ) {
        self.text_aligned_rgb(x, y, size, font, text, r, g, b, PdfTextAlign::Left, None);
    }

    /// Draw single-line text aligned to `anchor_x` (`Left`, `Center`, or `Right`)
    /// with optional explicit BiDi direction (`rtl_hint`) for complex scripts.
    #[allow(clippy::too_many_arguments)]
    pub fn text_aligned_rgb(
        &mut self,
        anchor_x: f32,
        y: f32,
        size: f32,
        font: PdfFont,
        text: &str,
        r: f32,
        g: f32,
        b: f32,
        align: PdfTextAlign,
        rtl_hint: Option<bool>,
    ) {
        let unicode = !pdf_can_encode_win_ansi(text);
        self.commands.push_str("BT\n");
        self.commands
            .push_str(&format!("{r:.3} {g:.3} {b:.3} rg\n"));
        if unicode && font.is_bold() {
            let stroke_w = (size * 0.024).clamp(0.18, 0.72);
            self.commands.push_str(&format!(
                "{r:.3} {g:.3} {b:.3} RG\n{stroke_w:.2} w\n2 Tr\n"
            ));
        }
        let shear = if unicode && font.is_italic() { 0.20 } else { 0.0 };
        if unicode {
            let index = self.unicode_texts.len();
            self.unicode_texts.push(UnicodeText {
                text: text.to_string(),
                anchor_x,
                y,
                size,
                shear,
                align,
                rtl_hint,
            });
            self.commands
                .push_str(&format!("__LO_UNICODE_TEXT_{index}__\n"));
        } else {
            let x = match align {
                PdfTextAlign::Left => anchor_x,
                PdfTextAlign::Center => anchor_x - measure_win_ansi_width(text, size, font) * 0.5,
                PdfTextAlign::Right => anchor_x - measure_win_ansi_width(text, size, font),
            };
            self.commands
                .push_str(&format!("/{} {size} Tf\n", font.resource_name()));
            self.commands
                .push_str(&format!("1 0 {shear:.2} 1 {x:.2} {y:.2} Tm\n"));
            self.commands.push('(');
            self.commands.push_str(&pdf_escape_win_ansi(text));
            self.commands.push_str(") Tj\n");
        }
        if unicode && font.is_bold() {
            self.commands.push_str("0 Tr\n1 w\n0 0 0 RG\n");
        }
        self.commands.push_str("ET\n0 0 0 rg\n");
    }

    pub fn line(&mut self, x1: f32, y1: f32, x2: f32, y2: f32) {
        self.commands
            .push_str(&format!("{:.2} {:.2} m {:.2} {:.2} l S\n", x1, y1, x2, y2));
    }

    pub fn line_rgb(&mut self, x1: f32, y1: f32, x2: f32, y2: f32, r: f32, g: f32, b: f32) {
        self.commands.push_str(&format!(
            "{r:.3} {g:.3} {b:.3} RG\n{:.2} {:.2} m {:.2} {:.2} l S\n0 0 0 RG\n",
            x1, y1, x2, y2
        ));
    }

    pub fn line_width(&mut self, width: f32) {
        self.commands.push_str(&format!("{width:.2} w\n"));
    }

    pub fn rect_stroke(&mut self, x: f32, y: f32, width: f32, height: f32) {
        self.commands.push_str(&format!(
            "{:.2} {:.2} {:.2} {:.2} re S\n",
            x, y, width, height
        ));
    }

    pub fn rect_stroke_rgb(
        &mut self,
        x: f32,
        y: f32,
        width: f32,
        height: f32,
        r: f32,
        g: f32,
        b: f32,
    ) {
        self.commands.push_str(&format!(
            "{r:.3} {g:.3} {b:.3} RG\n{:.2} {:.2} {:.2} {:.2} re S\n0 0 0 RG\n",
            x, y, width, height
        ));
    }

    pub fn rect_fill_rgb(
        &mut self,
        x: f32,
        y: f32,
        width: f32,
        height: f32,
        r: f32,
        g: f32,
        b: f32,
    ) {
        self.commands.push_str(&format!(
            "{r:.3} {g:.3} {b:.3} rg\n{:.2} {:.2} {:.2} {:.2} re f\n0 0 0 rg\n",
            x, y, width, height
        ));
    }

    pub fn rect_fill_stroke_rgb(
        &mut self,
        x: f32,
        y: f32,
        width: f32,
        height: f32,
        fill: (f32, f32, f32),
        stroke: (f32, f32, f32),
    ) {
        self.commands.push_str(&format!(
            "{:.3} {:.3} {:.3} rg\n{:.3} {:.3} {:.3} RG\n{:.2} {:.2} {:.2} {:.2} re B\n0 0 0 rg\n0 0 0 RG\n",
            fill.0, fill.1, fill.2, stroke.0, stroke.1, stroke.2, x, y, width, height
        ));
    }

    pub fn polygon_fill_stroke_rgb(
        &mut self,
        points: &[(f32, f32)],
        fill: (f32, f32, f32),
        stroke: (f32, f32, f32),
    ) {
        let Some((first, rest)) = points.split_first() else {
            return;
        };
        if points.len() < 3 {
            return;
        }
        self.commands.push_str(&format!(
            "{:.3} {:.3} {:.3} rg\n{:.3} {:.3} {:.3} RG\n{:.2} {:.2} m\n",
            fill.0, fill.1, fill.2, stroke.0, stroke.1, stroke.2, first.0, first.1
        ));
        for point in rest {
            self.commands
                .push_str(&format!("{:.2} {:.2} l\n", point.0, point.1));
        }
        self.commands.push_str("h B\n0 0 0 rg\n0 0 0 RG\n");
    }

    pub fn ellipse_stroke_rgb(
        &mut self,
        cx: f32,
        cy: f32,
        rx: f32,
        ry: f32,
        r: f32,
        g: f32,
        b: f32,
    ) {
        let kappa = 0.552_284_8_f32;
        let ox = rx * kappa;
        let oy = ry * kappa;
        self.commands.push_str(&format!(
            "{r:.3} {g:.3} {b:.3} RG\n{:.2} {:.2} m\n{:.2} {:.2} {:.2} {:.2} {:.2} {:.2} c\n{:.2} {:.2} {:.2} {:.2} {:.2} {:.2} c\n{:.2} {:.2} {:.2} {:.2} {:.2} {:.2} c\n{:.2} {:.2} {:.2} {:.2} {:.2} {:.2} c\nS\n0 0 0 RG\n",
            cx - rx,
            cy,
            cx - rx,
            cy + oy,
            cx - ox,
            cy + ry,
            cx,
            cy + ry,
            cx + ox,
            cy + ry,
            cx + rx,
            cy + oy,
            cx + rx,
            cy,
            cx + rx,
            cy - oy,
            cx + ox,
            cy - ry,
            cx,
            cy - ry,
            cx - ox,
            cy - ry,
            cx - rx,
            cy - oy,
            cx - rx,
            cy
        ));
    }

    pub fn ellipse_fill_rgb(
        &mut self,
        cx: f32,
        cy: f32,
        rx: f32,
        ry: f32,
        r: f32,
        g: f32,
        b: f32,
    ) {
        let kappa = 0.552_284_8_f32;
        let ox = rx * kappa;
        let oy = ry * kappa;
        self.commands.push_str(&format!(
            "{r:.3} {g:.3} {b:.3} rg\n{:.2} {:.2} m\n{:.2} {:.2} {:.2} {:.2} {:.2} {:.2} c\n{:.2} {:.2} {:.2} {:.2} {:.2} {:.2} c\n{:.2} {:.2} {:.2} {:.2} {:.2} {:.2} c\n{:.2} {:.2} {:.2} {:.2} {:.2} {:.2} c\nf\n0 0 0 rg\n",
            cx - rx,
            cy,
            cx - rx,
            cy + oy,
            cx - ox,
            cy + ry,
            cx,
            cy + ry,
            cx + ox,
            cy + ry,
            cx + rx,
            cy + oy,
            cx + rx,
            cy,
            cx + rx,
            cy - oy,
            cx + ox,
            cy - ry,
            cx,
            cy - ry,
            cx - ox,
            cy - ry,
            cx - rx,
            cy - oy,
            cx - rx,
            cy
        ));
    }

    pub fn ellipse_fill_stroke_rgb(
        &mut self,
        cx: f32,
        cy: f32,
        rx: f32,
        ry: f32,
        fill: (f32, f32, f32),
        stroke: (f32, f32, f32),
    ) {
        let kappa = 0.552_284_8_f32;
        let ox = rx * kappa;
        let oy = ry * kappa;
        self.commands.push_str(&format!(
            "{:.3} {:.3} {:.3} rg\n{:.3} {:.3} {:.3} RG\n{:.2} {:.2} m\n{:.2} {:.2} {:.2} {:.2} {:.2} {:.2} c\n{:.2} {:.2} {:.2} {:.2} {:.2} {:.2} c\n{:.2} {:.2} {:.2} {:.2} {:.2} {:.2} c\n{:.2} {:.2} {:.2} {:.2} {:.2} {:.2} c\nB\n0 0 0 rg\n0 0 0 RG\n",
            fill.0,
            fill.1,
            fill.2,
            stroke.0,
            stroke.1,
            stroke.2,
            cx - rx,
            cy,
            cx - rx,
            cy + oy,
            cx - ox,
            cy + ry,
            cx,
            cy + ry,
            cx + ox,
            cy + ry,
            cx + rx,
            cy + oy,
            cx + rx,
            cy,
            cx + rx,
            cy - oy,
            cx + ox,
            cy - ry,
            cx,
            cy - ry,
            cx - ox,
            cy - ry,
            cx - rx,
            cy - oy,
            cx - rx,
            cy
        ));
    }

    pub fn raw(&mut self, command: &str) {
        self.commands.push_str(command);
        if !command.ends_with('\n') {
            self.commands.push('\n');
        }
    }

    pub fn image(&mut self, resource_name: &str, x: f32, y: f32, width: f32, height: f32) {
        self.commands.push_str(&format!(
            "q\n{width:.2} 0 0 {height:.2} {x:.2} {y:.2} cm\n/{resource_name} Do\nQ\n"
        ));
    }

    pub fn link(&mut self, x: f32, y: f32, width: f32, height: f32, uri: impl Into<String>) {
        self.links.push(PdfLink {
            x,
            y,
            width,
            height,
            uri: uri.into(),
        });
    }

    /// Begin a semantically tagged marked-content sequence. Each call must be
    /// paired with [`PdfPage::end_tag`]. The role should be a standard PDF
    /// structure type such as `P`, `H1`, `LI`, `Table`, `Figure`, or `Code`.
    pub fn begin_tag(&mut self, role: &str, alt: Option<&str>) {
        let role = role
            .chars()
            .filter(|ch| ch.is_ascii_alphanumeric())
            .collect::<String>();
        let role = if role.is_empty() { "Span" } else { &role };
        let mcid = self.tags.len();
        self.tags.push(PdfTag {
            role: role.to_string(),
            alt: alt.map(str::to_string),
            mcid,
        });
        self.commands
            .push_str(&format!("/{role} <</MCID {mcid}>> BDC\n"));
    }

    pub fn end_tag(&mut self) {
        self.commands.push_str("EMC\n");
    }

    pub fn begin_artifact(&mut self) {
        self.commands.push_str("/Artifact BMC\n");
    }

    pub fn end_artifact(&mut self) {
        self.commands.push_str("EMC\n");
    }
}

#[derive(Clone, Debug)]
struct PdfLink {
    x: f32,
    y: f32,
    width: f32,
    height: f32,
    uri: String,
}

#[derive(Clone, Debug)]
struct PdfTag {
    role: String,
    alt: Option<String>,
    mcid: usize,
}

#[derive(Clone, Debug)]
struct PdfImage {
    width: u32,
    height: u32,
    bytes: Vec<u8>,
    jpeg: bool,
    alpha: Option<Vec<u8>>,
}

#[derive(Clone, Debug, Default)]
pub struct PdfDocument {
    pages: Vec<PdfPage>,
    images: Vec<PdfImage>,
}

impl PdfDocument {
    pub fn new() -> Self {
        Self {
            pages: Vec::new(),
            images: Vec::new(),
        }
    }

    pub fn add_page(&mut self, width: f32, height: f32) -> usize {
        self.pages.push(PdfPage::new(width, height));
        self.pages.len() - 1
    }

    pub fn page_mut(&mut self, index: usize) -> Result<&mut PdfPage> {
        self.pages
            .get_mut(index)
            .ok_or_else(|| LoError::InvalidInput(format!("pdf page index out of range: {index}")))
    }

    pub fn pages(&self) -> &[PdfPage] {
        &self.pages
    }

    fn push_or_reuse_image(&mut self, candidate: PdfImage) -> String {
        if let Some(existing) = self.images.iter().position(|img| {
            img.jpeg == candidate.jpeg
                && img.width == candidate.width
                && img.height == candidate.height
                && img.bytes == candidate.bytes
                && img.alpha == candidate.alpha
        }) {
            return format!("Im{}", existing + 1);
        }
        self.images.push(candidate);
        format!("Im{}", self.images.len())
    }

    pub fn add_rgb_image(&mut self, width: u32, height: u32, bytes: Vec<u8>) -> String {
        self.push_or_reuse_image(PdfImage {
            width,
            height,
            bytes,
            jpeg: false,
            alpha: None,
        })
    }

    pub fn add_jpeg_image(&mut self, width: u32, height: u32, bytes: Vec<u8>) -> String {
        self.push_or_reuse_image(PdfImage {
            width,
            height,
            bytes,
            jpeg: true,
            alpha: None,
        })
    }

    /// Embed RGBA pixels with a PDF soft mask, preserving transparency over
    /// earlier page elements rather than flattening against an assumed white page.
    pub fn add_rgba_image(&mut self, width: u32, height: u32, pixels: &[u8]) -> Result<String> {
        let expected = (width as usize)
            .checked_mul(height as usize)
            .and_then(|n| n.checked_mul(4));
        if expected != Some(pixels.len()) || width == 0 || height == 0 {
            return Err(LoError::InvalidInput(
                "RGBA image dimensions do not match pixels".into(),
            ));
        }
        let mut rgb = Vec::with_capacity(pixels.len() / 4 * 3);
        let mut alpha = Vec::with_capacity(pixels.len() / 4);
        for pixel in pixels.chunks_exact(4) {
            rgb.extend_from_slice(&pixel[..3]);
            alpha.push(pixel[3]);
        }
        let alpha = alpha.iter().any(|value| *value != 255).then_some(alpha);
        Ok(self.push_or_reuse_image(PdfImage {
            width,
            height,
            bytes: rgb,
            jpeg: false,
            alpha,
        }))
    }

    pub fn finish(self) -> Vec<u8> {
        self.try_finish()
            .expect("PDF text contains Unicode that no installed font can preserve")
    }

    pub fn try_finish(self) -> Result<Vec<u8>> {
        if self.pages.is_empty() {
            return empty_pdf();
        }
        let unicode_chars = self
            .pages
            .iter()
            .flat_map(|page| page.unicode_texts.iter())
            .flat_map(|text| text.text.chars())
            .collect::<BTreeSet<_>>();
        let (unicode_fonts, shaped_pages) = if unicode_chars.is_empty() {
            (Vec::new(), Vec::new())
        } else {
            let faces = select_font_faces(&unicode_chars)?;
            let mut used_gids: Vec<BTreeSet<u16>> = vec![BTreeSet::new(); faces.len()];
            let mut gid_to_unicode: Vec<BTreeMap<u16, String>> = vec![BTreeMap::new(); faces.len()];
            let mut all_shaped = Vec::with_capacity(self.pages.len());
            for page in &self.pages {
                let mut page_shaped = Vec::with_capacity(page.unicode_texts.len());
                for item in &page.unicode_texts {
                    let shaped = shape_line(&item.text, item.rtl_hint, &faces)?;
                    for run in &shaped.runs {
                        for glyph in &run.glyphs {
                            used_gids[run.font_index].insert(glyph.old_gid);
                            if !glyph.cluster_text.is_empty() {
                                // Emit RTL multi-codepoint ligatures (such as Arabic Lam-Alef
                                // `لا`) in visual left-to-right codepoint order so PDF
                                // extractors' visual-to-logical BiDi pass restores the exact
                                // logical sequence.
                                let cmap_text = if run.is_rtl
                                    && glyph.cluster_text.chars().count() > 1
                                {
                                    glyph.cluster_text.chars().rev().collect()
                                } else {
                                    glyph.cluster_text.clone()
                                };
                                gid_to_unicode[run.font_index]
                                    .entry(glyph.old_gid)
                                    .or_insert(cmap_text);
                            }
                        }
                    }
                    page_shaped.push(shaped);
                }
                all_shaped.push(page_shaped);
            }
            let mut embedded = Vec::with_capacity(faces.len());
            for (idx, face) in faces.iter().enumerate() {
                if used_gids[idx].is_empty() {
                    // Ensure at least glyph 0 is valid if a face was selected but
                    // every character ended up covered by an earlier face.
                    used_gids[idx].insert(0);
                }
                embedded.push(build_embedded_font_from_gids(
                    face,
                    &used_gids[idx],
                    &gid_to_unicode[idx],
                )?);
            }
            (embedded, all_shaped)
        };
        let mut objects: Vec<Vec<u8>> = Vec::new();
        objects.push(Vec::new()); // catalog
        objects.push(Vec::new()); // pages tree
        for font in [
            PdfFont::Helvetica,
            PdfFont::HelveticaBold,
            PdfFont::HelveticaOblique,
            PdfFont::Courier,
            PdfFont::TimesRoman,
            PdfFont::TimesBold,
            PdfFont::TimesItalic,
            PdfFont::HelveticaBoldOblique,
            PdfFont::TimesBoldItalic,
        ] {
            objects.push(
                format!(
                    "<< /Type /Font /Subtype /Type1 /BaseFont /{} /Encoding /WinAnsiEncoding >>",
                    font.base_font()
                )
                .into_bytes(),
            );
        }
        let unicode_font_objects = unicode_fonts
            .iter()
            .map(|font| append_unicode_font_objects(&mut objects, font))
            .collect::<Vec<_>>();
        let page_start = objects.len() + 1;
        let image_start = page_start + self.pages.len() * 2;
        let mask_start = image_start + self.images.len();
        let annotation_start =
            mask_start + self.images.iter().filter(|image| image.alpha.is_some()).count();
        let annotation_count = self
            .pages
            .iter()
            .map(|page| page.links.len())
            .sum::<usize>();
        let structure_element_start = annotation_start + annotation_count;
        let structure_element_count = self.pages.iter().map(|page| page.tags.len()).sum::<usize>();
        let parent_tree_obj = structure_element_start + structure_element_count;
        let structure_tree_obj = parent_tree_obj + 1;
        let xobjects = if self.images.is_empty() {
            String::new()
        } else {
            format!(
                " /XObject << {} >>",
                self.images
                    .iter()
                    .enumerate()
                    .map(|(index, _)| format!("/Im{} {} 0 R", index + 1, image_start + index))
                    .collect::<Vec<_>>()
                    .join(" ")
            )
        };
        let mut kids = Vec::new();
        let mut annotations_before_page = 0usize;
        for (index, page) in self.pages.iter().enumerate() {
            let page_obj = page_start + index * 2;
            let content_obj = page_obj + 1;
            kids.push(format!("{} 0 R", page_obj));
            let unicode_resource = unicode_font_objects
                .iter()
                .enumerate()
                .map(|(font_index, object)| format!(" /FU{font_index} {object} 0 R"))
                .collect::<String>();
            let resources = format!("<< /Font << /F1 3 0 R /F2 4 0 R /F3 5 0 R /F4 6 0 R /F5 7 0 R /F6 8 0 R /F7 9 0 R /F8 10 0 R /F9 11 0 R{unicode_resource} >>{xobjects} >>");
            let annotations = if page.links.is_empty() {
                String::new()
            } else {
                format!(
                    " /Annots [{}]",
                    (0..page.links.len())
                        .map(|offset| format!(
                            "{} 0 R",
                            annotation_start + annotations_before_page + offset
                        ))
                        .collect::<Vec<_>>()
                        .join(" ")
                )
            };
            objects.push(format!(
                "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 {:.2} {:.2}] /Resources {} /Contents {} 0 R /StructParents {}{} >>",
                page.width, page.height, resources, content_obj, index, annotations
            ).into_bytes());
            let page_shaped = shaped_pages
                .get(index)
                .map(Vec::as_slice)
                .unwrap_or(&[]);
            let commands = render_page_commands(page, page_shaped, &unicode_fonts)?;
            objects.push(
                format!(
                    "<< /Length {} >>\nstream\n{}endstream",
                    commands.len(),
                    commands
                )
                .into_bytes(),
            );
            annotations_before_page += page.links.len();
        }
        let mut mask_index = 0;
        for image in &self.images {
            let mask = if image.alpha.is_some() {
                let reference = format!(" /SMask {} 0 R", mask_start + mask_index);
                mask_index += 1;
                reference
            } else {
                String::new()
            };
            let (filter, stream_bytes): (&str, std::borrow::Cow<'_, [u8]>) = if image.jpeg {
                (" /Filter /DCTDecode", std::borrow::Cow::Borrowed(&image.bytes))
            } else {
                let compressed = crate::deflate::compress_zlib_fast(&image.bytes);
                if compressed.len() < image.bytes.len() {
                    (" /Filter /FlateDecode", std::borrow::Cow::Owned(compressed))
                } else {
                    ("", std::borrow::Cow::Borrowed(&image.bytes))
                }
            };
            let mut object = format!(
                "<< /Type /XObject /Subtype /Image /Width {} /Height {} /ColorSpace /DeviceRGB /BitsPerComponent 8{filter}{mask} /Length {} >>\nstream\n",
                image.width, image.height, stream_bytes.len()
            ).into_bytes();
            object.extend_from_slice(&stream_bytes);
            object.extend_from_slice(b"\nendstream");
            objects.push(object);
        }
        for image in &self.images {
            if let Some(alpha) = &image.alpha {
                let compressed = crate::deflate::compress_zlib_fast(alpha);
                let (filter, stream_bytes): (&str, &[u8]) = if compressed.len() < alpha.len() {
                    (" /Filter /FlateDecode", &compressed)
                } else {
                    ("", alpha)
                };
                let mut object = format!(
                    "<< /Type /XObject /Subtype /Image /Width {} /Height {} /ColorSpace /DeviceGray /BitsPerComponent 8{filter} /Length {} >>\nstream\n",
                    image.width, image.height, stream_bytes.len()
                )
                .into_bytes();
                object.extend_from_slice(stream_bytes);
                object.extend_from_slice(b"\nendstream");
                objects.push(object);
            }
        }
        for (page_index, page) in self.pages.iter().enumerate() {
            let page_obj = page_start + page_index * 2;
            for link in &page.links {
                let uri = pdf_text_string(&link.uri);
                objects.push(
                    format!(
                        "<< /Type /Annot /Subtype /Link /P {page_obj} 0 R /Rect [{:.2} {:.2} {:.2} {:.2}] /Border [0 0 0] /A << /S /URI /URI {uri} >> >>",
                        link.x,
                        link.y,
                        link.x + link.width,
                        link.y + link.height
                    )
                    .into_bytes(),
                );
            }
        }
        let mut structure_refs = Vec::new();
        let mut parent_tree_entries = Vec::new();
        let mut tags_before_page = 0usize;
        for (page_index, page) in self.pages.iter().enumerate() {
            let page_obj = page_start + page_index * 2;
            let refs = (0..page.tags.len())
                .map(|offset| structure_element_start + tags_before_page + offset)
                .collect::<Vec<_>>();
            parent_tree_entries.push(format!(
                "{page_index} [{}]",
                refs.iter()
                    .map(|object| format!("{object} 0 R"))
                    .collect::<Vec<_>>()
                    .join(" ")
            ));
            for (tag, object) in page.tags.iter().zip(refs) {
                let alt = tag
                    .alt
                    .as_ref()
                    .map_or_else(String::new, |value| format!(" /Alt {}", pdf_text_string(value)));
                objects.push(
                    format!(
                        "<< /Type /StructElem /S /{} /P {} 0 R /Pg {} 0 R /K {}{} >>",
                        tag.role, structure_tree_obj, page_obj, tag.mcid, alt
                    )
                    .into_bytes(),
                );
                structure_refs.push(format!("{object} 0 R"));
            }
            tags_before_page += page.tags.len();
        }
        objects.push(format!("<< /Nums [{}] >>", parent_tree_entries.join(" ")).into_bytes());
        objects.push(
            format!(
                "<< /Type /StructTreeRoot /K [{}] /ParentTree {} 0 R /ParentTreeNextKey {} >>",
                structure_refs.join(" "),
                parent_tree_obj,
                self.pages.len()
            )
            .into_bytes(),
        );
        let language = document_language(&unicode_chars);
        objects[0] = format!(
            "<< /Type /Catalog /Pages 2 0 R /Lang ({language}) /MarkInfo << /Marked true >> /StructTreeRoot {} 0 R >>",
            structure_tree_obj
        )
        .into_bytes();
        objects[1] = format!(
            "<< /Type /Pages /Count {} /Kids [{}] >>",
            self.pages.len(),
            kids.join(" ")
        )
        .into_bytes();
        Ok(pdf_from_binary_objects(&objects))
    }
}

fn empty_pdf() -> Result<Vec<u8>> {
    let mut doc = PdfDocument::new();
    let page = doc.add_page(595.0, 842.0);
    let _ = doc
        .page_mut(page)
        .map(|p| p.text(50.0, 792.0, 12.0, PdfFont::Helvetica, ""));
    doc.try_finish()
}

fn render_page_commands(
    page: &PdfPage,
    shaped_lines: &[ShapedLine],
    unicode_fonts: &[EmbeddedUnicodeFont],
) -> Result<String> {
    if page.unicode_texts.is_empty() {
        return Ok(page.commands.clone());
    }
    const PREFIX: &str = "__LO_UNICODE_TEXT_";
    const SUFFIX: &str = "__";
    let src = page.commands.as_str();
    let mut out = String::with_capacity(src.len() + page.unicode_texts.len() * 64);
    let mut cursor = 0usize;
    while let Some(rel) = src[cursor..].find(PREFIX) {
        let start = cursor + rel;
        out.push_str(&src[cursor..start]);
        let num_start = start + PREFIX.len();
        if let Some(end_rel) = src[num_start..].find(SUFFIX) {
            let num_end = num_start + end_rel;
            if let Ok(index) = src[num_start..num_end].parse::<usize>() {
                if let (Some(text), Some(shaped)) =
                    (page.unicode_texts.get(index), shaped_lines.get(index))
                {
                    let encoded = encode_shaped_unicode_line(text, shaped, unicode_fonts);
                    out.push_str(&encoded);
                    cursor = num_end + SUFFIX.len();
                    continue;
                }
            }
        }
        out.push_str(PREFIX);
        cursor = num_start;
    }
    out.push_str(&src[cursor..]);
    Ok(out)
}

fn encode_shaped_unicode_line(
    meta: &UnicodeText,
    shaped: &ShapedLine,
    fonts: &[EmbeddedUnicodeFont],
) -> String {
    let total_w_pt = shaped.total_advance_1000 * meta.size / 1000.0;
    let start_x = match meta.align {
        PdfTextAlign::Left => meta.anchor_x,
        PdfTextAlign::Center => meta.anchor_x - total_w_pt * 0.5,
        PdfTextAlign::Right => meta.anchor_x - total_w_pt,
    };

    let mut out = String::new();
    let mut cur_x = start_x;
    out.push_str(&format!(
        "1 0 {:.2} 1 {cur_x:.2} {:.2} Tm\n",
        meta.shear, meta.y
    ));

    for run in &shaped.runs {
        if run.glyphs.is_empty() {
            continue;
        }
        let font = &fonts[run.font_index];
        let use_actual = ShapedLine::needs_actual_text(run) && !run.logical_text.is_empty();
        if use_actual {
            out.push_str(&format!(
                "/Span <</ActualText <FEFF{}>>> BDC\n",
                utf16be_hex_str(&run.logical_text)
            ));
        }
        out.push_str(&format!("/FU{} {} Tf\n", run.font_index, meta.size));
        emit_shaped_run_glyphs(&mut out, run, font, meta, &mut cur_x);
        if use_actual {
            out.push_str("EMC\n");
        }
    }
    out
}

fn emit_shaped_run_glyphs(
    out: &mut String,
    run: &ShapedRun,
    font: &EmbeddedUnicodeFont,
    meta: &UnicodeText,
    cur_x: &mut f32,
) {
    let mut tj_buf = String::new();
    let mut hex_buf = String::new();

    let flush_hex = |tj_buf: &mut String, hex_buf: &mut String| {
        if !hex_buf.is_empty() {
            tj_buf.push('<');
            tj_buf.push_str(hex_buf);
            tj_buf.push('>');
            hex_buf.clear();
        }
    };
    let flush_tj = |out: &mut String, tj_buf: &mut String, hex_buf: &mut String| {
        flush_hex(tj_buf, hex_buf);
        if !tj_buf.is_empty() {
            out.push('[');
            out.push_str(tj_buf);
            out.push_str("] TJ\n");
            tj_buf.clear();
        }
    };

    let scale = meta.size / 1000.0;
    for glyph in &run.glyphs {
        let Some(cid) = font.remap_gid(glyph.old_gid) else {
            continue;
        };
        let has_offset = glyph.x_offset_1000.abs() > 0.5 || glyph.y_offset_1000.abs() > 0.5;
        if has_offset {
            flush_tj(out, &mut tj_buf, &mut hex_buf);
            let gx = *cur_x + glyph.x_offset_1000 * scale;
            let gy = meta.y + glyph.y_offset_1000 * scale;
            out.push_str(&format!(
                "1 0 {:.2} 1 {gx:.2} {gy:.2} Tm\n<{cid:04X}> Tj\n",
                meta.shear
            ));
            *cur_x += glyph.x_advance_1000 * scale;
            out.push_str(&format!(
                "1 0 {:.2} 1 {:.2} {:.2} Tm\n",
                meta.shear, *cur_x, meta.y
            ));
        } else {
            hex_buf.push_str(&format!("{cid:04X}"));
            let nominal_w = font.width_1000_for_cid(cid);
            let adjust = (nominal_w - glyph.x_advance_1000).round() as i32;
            if adjust != 0 {
                flush_hex(&mut tj_buf, &mut hex_buf);
                tj_buf.push_str(&format!(" {adjust} "));
            }
            *cur_x += glyph.x_advance_1000 * scale;
        }
    }
    flush_tj(out, &mut tj_buf, &mut hex_buf);
}

fn append_unicode_font_objects(
    objects: &mut Vec<Vec<u8>>,
    font: &EmbeddedUnicodeFont,
) -> usize {
    let type0_obj = objects.len() + 1;
    let descendant_obj = type0_obj + 1;
    let descriptor_obj = type0_obj + 2;
    let font_file_obj = type0_obj + 3;
    let to_unicode_obj = type0_obj + 4;
    let descendant_subtype = if font.is_true_type {
        "CIDFontType2"
    } else {
        "CIDFontType0"
    };
    let font_file_key = if font.is_true_type {
        "FontFile2"
    } else {
        "FontFile3"
    };
    let font_file_extra = if font.is_true_type {
        format!(" /Length1 {}", font.bytes.len())
    } else {
        " /Subtype /OpenType".to_string()
    };
    objects.push(
        format!(
            "<< /Type /Font /Subtype /Type0 /BaseFont /{} /Encoding /Identity-H /DescendantFonts [{} 0 R] /ToUnicode {} 0 R >>",
            font.base_name, descendant_obj, to_unicode_obj
        )
        .into_bytes(),
    );
    objects.push(
        format!(
            "<< /Type /Font /Subtype /{descendant_subtype} /BaseFont /{} /CIDSystemInfo << /Registry (Adobe) /Ordering (Identity) /Supplement 0 >> /FontDescriptor {} 0 R /W [0 [{}]]{} >>",
            font.base_name,
            descriptor_obj,
            font.widths_array(),
            if font.is_true_type { " /CIDToGIDMap /Identity" } else { "" }
        )
        .into_bytes(),
    );
    objects.push(
        format!(
            "<< /Type /FontDescriptor /FontName /{} /Flags 32 /FontBBox [{} {} {} {}] /ItalicAngle {:.2} /Ascent {} /Descent {} /CapHeight {} /StemV 80 /{} {} 0 R >>",
            font.base_name,
            font.bbox.0,
            font.bbox.1,
            font.bbox.2,
            font.bbox.3,
            font.italic_angle,
            font.ascent,
            font.descent,
            font.ascent,
            font_file_key,
            font_file_obj
        )
        .into_bytes(),
    );
    let mut font_stream = format!(
        "<< /Length {}{} >>\nstream\n",
        font.bytes.len(),
        font_file_extra
    )
    .into_bytes();
    font_stream.extend_from_slice(&font.bytes);
    font_stream.extend_from_slice(b"\nendstream");
    objects.push(font_stream);
    let cmap = font.to_unicode_cmap();
    let mut cmap_stream = format!("<< /Length {} >>\nstream\n", cmap.len()).into_bytes();
    cmap_stream.extend_from_slice(&cmap);
    cmap_stream.extend_from_slice(b"endstream");
    objects.push(cmap_stream);
    type0_obj
}

fn document_language(chars: &BTreeSet<char>) -> &'static str {
    if chars.iter().any(|ch| matches!(*ch as u32, 0x0600..=0x06FF | 0x0750..=0x077F | 0x08A0..=0x08FF)) {
        "ar"
    } else if chars.iter().any(|ch| matches!(*ch as u32, 0x0590..=0x05FF)) {
        "he"
    } else if chars.iter().any(|ch| matches!(*ch as u32, 0x4E00..=0x9FFF | 0x3400..=0x4DBF)) {
        "zh-CN"
    } else if chars.iter().any(|ch| matches!(*ch as u32, 0x3040..=0x30FF)) {
        "ja"
    } else if chars.iter().any(|ch| matches!(*ch as u32, 0xAC00..=0xD7AF)) {
        "ko"
    } else if chars.is_empty() {
        "en-US"
    } else {
        "und"
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn finish_emits_valid_pdf() {
        let mut doc = PdfDocument::new();
        let p = doc.add_page(595.0, 842.0);
        doc.page_mut(p).unwrap().text_rgb(
            50.0,
            792.0,
            12.0,
            PdfFont::TimesRoman,
            "hello",
            1.0,
            0.0,
            0.0,
        );
        let bytes = doc.finish();
        assert!(bytes.starts_with(b"%PDF-1.4"));
        assert!(bytes.ends_with(b"%%EOF\n"));
    }

    #[test]
    fn finish_emits_clickable_link_annotation() {
        let mut doc = PdfDocument::new();
        let page = doc.add_page(300.0, 200.0);
        doc.page_mut(page)
            .unwrap()
            .link(20.0, 40.0, 80.0, 14.0, "https://example.com");
        let bytes = doc.finish();
        assert!(bytes
            .windows(b"/Subtype /Link".len())
            .any(|window| window == b"/Subtype /Link"));
        assert!(bytes
            .windows(b"https://example.com".len())
            .any(|window| window == b"https://example.com"));
    }

    #[test]
    fn finish_emits_tagged_pdf_structure_tree() {
        let mut doc = PdfDocument::new();
        let page = doc.add_page(300.0, 200.0);
        let page = doc.page_mut(page).unwrap();
        page.begin_tag("H1", Some("Accessible heading"));
        page.text(20.0, 160.0, 16.0, PdfFont::HelveticaBold, "Heading");
        page.end_tag();
        let bytes = doc.finish();
        for marker in [
            b"/StructTreeRoot".as_slice(),
            b"/MarkInfo".as_slice(),
            b"/Marked true".as_slice(),
            b"/StructParents 0".as_slice(),
            b"/S /H1".as_slice(),
            b"/MCID 0".as_slice(),
        ] {
            assert!(bytes.windows(marker.len()).any(|window| window == marker));
        }
    }

    #[test]
    fn bold_unicode_text_sets_matching_stroke_color_for_faux_bold() {
        let mut doc = PdfDocument::new();
        let page = doc.add_page(400.0, 200.0);
        doc.page_mut(page).unwrap().text_aligned_rgb(
            380.0,
            120.0,
            18.0,
            PdfFont::HelveticaBold,
            "د وړاندې کولو لاره",
            0.769,
            0.592,
            0.235,
            PdfTextAlign::Right,
            Some(true),
        );
        let commands = &doc.pages()[0].commands;
        assert!(
            commands.contains("0.769 0.592 0.235 RG\n"),
            "bold Unicode faux-bold must stroke with the text fill color, not black: {commands}"
        );
        assert!(commands.contains("2 Tr\n"));
        assert!(commands.contains("0 Tr\n1 w\n0 0 0 RG\n"));
    }

    #[test]
    fn aligned_win_ansi_text_shifts_anchor_for_center_and_right() {
        let mut doc = PdfDocument::new();
        let page = doc.add_page(400.0, 200.0);
        {
            let p = doc.page_mut(page).unwrap();
            p.text_aligned_rgb(200.0, 150.0, 12.0, PdfFont::Helvetica, "01", 1.0, 1.0, 1.0, PdfTextAlign::Center, None);
            p.text_aligned_rgb(380.0, 120.0, 12.0, PdfFont::Helvetica, "02 / 24", 0.0, 0.0, 0.0, PdfTextAlign::Right, None);
        }
        let commands = &doc.pages()[0].commands;
        // Center anchor 200 - width("01")/2 (~193.3) < 200; Right anchor 380 - width("02 / 24") (~340) < 380.
        assert!(!commands.contains("1 200.00 150.00 Tm"), "center text was not shifted: {commands}");
        assert!(!commands.contains("1 380.00 120.00 Tm"), "right text was not shifted: {commands}");
    }
}
