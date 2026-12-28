//! Binary importers for `Presentation`.
//!
//! Supports `pptx`, `odp`, and a `txt` outline form.

use std::collections::BTreeMap;

use lo_core::{
    parse_xml_document, Alignment, ImageElement, LayoutPlaceholder, Length, LoError, Presentation,
    Rect, Result, Shape, ShapeKind, ShapeStyle, Size, Slide, SlideElement, SlideLayout,
    SlideMaster, TextBox, TextBoxShape, TextBoxStyle, VerticalAlignment, XmlItem, XmlNode,
};
use lo_zip::{rels_path_for, resolve_part_target, ZipArchive};

use crate::chart::{chart_row_title, graphic_frame_has_chart, load_pptx_chart_rows};

pub fn load_bytes(title: impl Into<String>, bytes: &[u8], format: &str) -> Result<Presentation> {
    let title = title.into();
    match format.to_ascii_lowercase().as_str() {
        "pptx" => from_pptx_bytes(title, bytes),
        "odp" => from_odp_bytes(title, bytes),
        "txt" | "text" => Ok(from_text_outline(title, &String::from_utf8_lossy(bytes))),
        other => Err(LoError::Unsupported(format!(
            "impress import format {other}"
        ))),
    }
}

pub fn from_text_outline(title: impl Into<String>, text: &str) -> Presentation {
    let mut deck = Presentation::new(title);
    let mut current = Slide {
        name: "Slide 1".to_string(),
        ..Slide::default()
    };
    let mut bullets: Vec<String> = Vec::new();
    let mut bullet_offset = 0u32;
    for line in text.lines() {
        let trimmed = line.trim();
        if let Some(rest) = trimmed.strip_prefix('#') {
            if !bullets.is_empty() {
                push_bullets(&mut current, &mut bullets);
            }
            if !current.elements.is_empty() || current.name != "Slide 1" {
                deck.slides.push(current);
                bullet_offset = 0;
            }
            current = Slide {
                name: rest.trim().to_string(),
                ..Slide::default()
            };
        } else if let Some(rest) = trimmed.strip_prefix('-') {
            bullets.push(rest.trim().to_string());
        } else if !trimmed.is_empty() {
            let _ = bullet_offset;
            current.elements.push(SlideElement::TextBox(TextBox {
                frame: Rect::new(
                    Length::mm(20.0),
                    Length::mm(20.0 + current.elements.len() as f32 * 15.0),
                    Length::mm(220.0),
                    Length::mm(12.0),
                ),
                text: trimmed.to_string(),
                style: TextBoxStyle::default(),
            }));
        }
    }
    if !bullets.is_empty() {
        push_bullets(&mut current, &mut bullets);
    }
    deck.slides.push(current);
    deck
}

fn push_bullets(slide: &mut Slide, bullets: &mut Vec<String>) {
    let body = bullets
        .drain(..)
        .map(|line| format!("• {line}"))
        .collect::<Vec<_>>()
        .join("\n");
    slide.elements.push(SlideElement::TextBox(TextBox {
        frame: Rect::new(
            Length::mm(20.0),
            Length::mm(40.0),
            Length::mm(220.0),
            Length::mm(80.0),
        ),
        text: body,
        style: TextBoxStyle::default(),
    }));
}

#[derive(Clone, Default)]
struct ColorContext {
    theme_colors: BTreeMap<String, String>,
    clr_map: BTreeMap<String, String>,
}

impl ColorContext {
    fn resolve_scheme(&self, name: &str) -> Option<String> {
        let mapped = self
            .clr_map
            .get(name)
            .map(String::as_str)
            .unwrap_or(match name {
                "bg1" => "lt1",
                "tx1" => "dk1",
                "bg2" => "lt2",
                "tx2" => "dk2",
                other => other,
            });
        self.theme_colors.get(mapped).cloned().or_else(|| {
            match mapped {
                "lt1" => Some("#FFFFFF".to_string()),
                "dk1" => Some("#000000".to_string()),
                _ => None,
            }
        })
    }
}

#[derive(Clone, Debug, Default)]
struct PartialRect {
    x: Option<f32>,
    y: Option<f32>,
    w: Option<f32>,
    h: Option<f32>,
}

impl PartialRect {
    fn merge(&self, fallback: &PartialRect) -> PartialRect {
        PartialRect {
            x: self.x.or(fallback.x),
            y: self.y.or(fallback.y),
            w: self.w.or(fallback.w),
            h: self.h.or(fallback.h),
        }
    }

    fn to_rect_opt(&self) -> Option<Rect> {
        let (Some(x), Some(y), Some(w), Some(h)) = (self.x, self.y, self.w, self.h) else {
            return None;
        };
        if w <= 0.0 || h <= 0.0 {
            return None;
        }
        Some(Rect::new(
            Length::mm(x),
            Length::mm(y),
            Length::mm(w),
            Length::mm(h),
        ))
    }

    fn to_rect_or_default(&self) -> Rect {
        Rect::new(
            Length::mm(self.x.unwrap_or(0.0)),
            Length::mm(self.y.unwrap_or(0.0)),
            Length::mm(self.w.unwrap_or(80.0)),
            Length::mm(self.h.unwrap_or(20.0)),
        )
    }
}

#[derive(Clone, Debug, Default)]
struct PlaceholderTemplate {
    ph_type: Option<String>,
    idx: Option<u32>,
    rect: PartialRect,
    textbox_style: TextBoxStyle,
}

#[derive(Clone, Default)]
struct ParsedMaster {
    name: String,
    background: Option<String>,
    elements: Vec<SlideElement>,
    placeholders: Vec<PlaceholderTemplate>,
    colors: ColorContext,
}

#[derive(Clone, Default)]
struct ParsedLayout {
    layout_name: String,
    master_name: String,
    placeholders: Vec<PlaceholderTemplate>,
    master_path: Option<String>,
}

struct RelationshipSet {
    by_id: BTreeMap<String, String>,
    by_type: Vec<(String, String)>,
}

impl RelationshipSet {
    fn find_target(&self, type_suffix: &str, path_hint: &str) -> Option<String> {
        self.by_type
            .iter()
            .find(|(rel_type, _)| rel_type.ends_with(type_suffix))
            .map(|(_, target)| target.clone())
            .or_else(|| {
                self.by_id
                    .values()
                    .find(|path| path.contains(path_hint))
                    .cloned()
            })
    }
}

pub fn from_pptx_bytes(title: impl Into<String>, bytes: &[u8]) -> Result<Presentation> {
    let _ = title.into();
    let zip = ZipArchive::new(bytes)?;
    let title: String = if zip.contains("docProps/core.xml") {
        parse_xml_document(&zip.read_string("docProps/core.xml")?)
            .ok()
            .and_then(|root| root.child("title").map(|n| n.text_content()))
            .map(|s| s.trim().to_string())
            .filter(|s| !s.is_empty())
            .unwrap_or_default()
    } else {
        String::new()
    };
    let presentation_xml = parse_xml_document(&zip.read_string("ppt/presentation.xml")?)?;
    let rels = parse_relationships_set(&zip, "ppt/presentation.xml")?;

    let mut deck = Presentation::new(title);
    if let Some(sld_sz) = presentation_xml.child("sldSz") {
        if let (Some(cx), Some(cy)) = (
            sld_sz.attr("cx").and_then(|v| v.parse::<f32>().ok()),
            sld_sz.attr("cy").and_then(|v| v.parse::<f32>().ok()),
        ) {
            let w_mm = cx / 36_000.0;
            let h_mm = cy / 36_000.0;
            if w_mm >= 50.0 && h_mm >= 50.0 {
                deck.page_size = Size::new(Length::mm(w_mm), Length::mm(h_mm));
            }
        }
    }

    let mut master_cache: BTreeMap<String, ParsedMaster> = BTreeMap::new();
    let mut layout_cache: BTreeMap<String, ParsedLayout> = BTreeMap::new();
    let mut registered_masters: BTreeMap<String, SlideMaster> = BTreeMap::new();
    let mut registered_layouts: BTreeMap<String, SlideLayout> = BTreeMap::new();

    if let Some(list) = presentation_xml.child("sldIdLst") {
        for (index, slide_id) in list.children_named("sldId").enumerate() {
            let rel_id = slide_id
                .attributes
                .get("r:id")
                .map(String::as_str)
                .or_else(|| {
                    slide_id
                        .attributes
                        .iter()
                        .find(|(k, _)| k.ends_with(":id"))
                        .map(|(_, v)| v.as_str())
                })
                .or_else(|| slide_id.attr("id"));
            let target = rel_id
                .and_then(|id| rels.by_id.get(id))
                .cloned()
                .unwrap_or_else(|| format!("ppt/slides/slide{}.xml", index + 1));
            if !zip.contains(&target) {
                continue;
            }
            let slide_root = parse_xml_document(&zip.read_string(&target)?)?;
            let slide_rels = parse_relationships_set(&zip, &target)?;

            let layout_path = slide_rels.find_target("/slideLayout", "slideLayouts/");
            let parsed_layout = if let Some(ref lp) = layout_path {
                load_pptx_layout(
                    &zip,
                    lp,
                    &mut layout_cache,
                    &mut master_cache,
                    &mut registered_masters,
                    &mut registered_layouts,
                )?
            } else {
                None
            };

            let parsed_master = parsed_layout
                .as_ref()
                .and_then(|l| l.master_path.as_ref())
                .and_then(|mp| master_cache.get(mp))
                .cloned();

            let color_ctx = parsed_master
                .as_ref()
                .map(|m| m.colors.clone())
                .unwrap_or_default();

            let show_master_sp = slide_root.attr("showMasterSp") != Some("0");
            let slide_bg = parse_pptx_background(&slide_root, &color_ctx);

            let (master_name, layout_name) = if let Some(ref layout) = parsed_layout {
                let effective_master = if !show_master_sp {
                    let blank_name = "Blank".to_string();
                    registered_masters
                        .entry(blank_name.clone())
                        .or_insert_with(|| SlideMaster {
                            name: blank_name.clone(),
                            background: None,
                            elements: Vec::new(),
                        });
                    blank_name
                } else {
                    layout.master_name.clone()
                };
                (effective_master, Some(layout.layout_name.clone()))
            } else {
                (String::new(), None)
            };

            let layout_phs = parsed_layout
                .as_ref()
                .map(|l| l.placeholders.as_slice())
                .unwrap_or(&[]);
            let master_phs = parsed_master
                .as_ref()
                .map(|m| m.placeholders.as_slice())
                .unwrap_or(&[]);

            let notes = load_pptx_notes(&zip, &slide_rels.by_id)?;
            let chart_rows = load_pptx_chart_rows(&zip, &slide_root, &slide_rels.by_id)?;
            let table_texts = collect_pptx_table_texts(&slide_root);
            let mut slide = parse_pptx_slide(
                &slide_root,
                notes,
                chart_rows,
                table_texts,
                &zip,
                &slide_rels.by_id,
                &color_ctx,
                layout_phs,
                master_phs,
            )?;
            slide.master_name = master_name;
            slide.layout_name = layout_name;
            slide.background = slide_bg;
            deck.slides.push(slide);
        }
    }

    deck.masters = registered_masters.into_values().collect();
    deck.layouts = registered_layouts.into_values().collect();

    if deck.slides.is_empty() {
        deck.slides.push(Slide::default());
    }
    Ok(deck)
}

fn load_pptx_master(
    zip: &ZipArchive,
    master_path: &str,
    master_cache: &mut BTreeMap<String, ParsedMaster>,
    registered_masters: &mut BTreeMap<String, SlideMaster>,
) -> Result<Option<ParsedMaster>> {
    if let Some(existing) = master_cache.get(master_path) {
        return Ok(Some(existing.clone()));
    }
    if !zip.contains(master_path) {
        return Ok(None);
    }
    let root = parse_xml_document(&zip.read_string(master_path)?)?;
    let rels = parse_relationships_set(zip, master_path)?;
    let theme_path = rels
        .find_target("/theme", "theme/")
        .or_else(|| zip.contains("ppt/theme/theme1.xml").then(|| "ppt/theme/theme1.xml".to_string()));
    let theme_colors = match theme_path {
        Some(ref tp) if zip.contains(tp) => parse_theme_colors(zip, tp).unwrap_or_default(),
        _ => BTreeMap::new(),
    };
    let clr_map = parse_clr_map(&root);
    let colors = ColorContext {
        theme_colors,
        clr_map,
    };

    let idx = master_cache.len() + 1;
    let raw_name = root
        .child("cSld")
        .and_then(|c| c.attr("name"))
        .map(str::trim)
        .filter(|s| !s.is_empty());
    let base_name = raw_name
        .map(sanitize_odf_name)
        .filter(|s| !s.is_empty())
        .unwrap_or_else(|| format!("Master{idx}"));
    let name = unique_name(&base_name, registered_masters);

    let background = parse_pptx_background(&root, &colors);
    let mut elements = Vec::new();
    let mut placeholders = Vec::new();
    if let Some(sp_tree) = root.child("cSld").and_then(|n| n.child("spTree")) {
        walk_pptx_template_tree(
            sp_tree,
            &mut elements,
            &mut placeholders,
            zip,
            &rels.by_id,
            &colors,
            &[],
        )?;
    }

    registered_masters.insert(
        name.clone(),
        SlideMaster {
            name: name.clone(),
            background: background.clone(),
            elements: elements.clone(),
        },
    );

    let parsed = ParsedMaster {
        name,
        background,
        elements,
        placeholders,
        colors,
    };
    master_cache.insert(master_path.to_string(), parsed.clone());
    Ok(Some(parsed))
}

fn load_pptx_layout(
    zip: &ZipArchive,
    layout_path: &str,
    layout_cache: &mut BTreeMap<String, ParsedLayout>,
    master_cache: &mut BTreeMap<String, ParsedMaster>,
    registered_masters: &mut BTreeMap<String, SlideMaster>,
    registered_layouts: &mut BTreeMap<String, SlideLayout>,
) -> Result<Option<ParsedLayout>> {
    if let Some(existing) = layout_cache.get(layout_path) {
        return Ok(Some(existing.clone()));
    }
    if !zip.contains(layout_path) {
        return Ok(None);
    }
    let root = parse_xml_document(&zip.read_string(layout_path)?)?;
    let rels = parse_relationships_set(zip, layout_path)?;
    let master_path = rels
        .find_target("/slideMaster", "slideMasters/")
        .or_else(|| {
            zip.contains("ppt/slideMasters/slideMaster1.xml")
                .then(|| "ppt/slideMasters/slideMaster1.xml".to_string())
        });

    let master = match master_path {
        Some(ref mp) => load_pptx_master(zip, mp, master_cache, registered_masters)?,
        None => None,
    };

    let colors = master
        .as_ref()
        .map(|m| m.colors.clone())
        .unwrap_or_default();
    let master_phs = master
        .as_ref()
        .map(|m| m.placeholders.as_slice())
        .unwrap_or(&[]);

    let idx = layout_cache.len() + 1;
    let display_name = root
        .child("cSld")
        .and_then(|c| c.attr("name"))
        .map(str::trim)
        .unwrap_or("")
        .to_string();
    let base_layout_name = if !display_name.is_empty() {
        sanitize_odf_name(&display_name)
    } else {
        format!("AL{idx}")
    };
    let layout_name = unique_name(
        if base_layout_name.is_empty() {
            "AL"
        } else {
            &base_layout_name
        },
        registered_layouts,
    );

    let show_master_sp = root.attr("showMasterSp") != Some("0");
    let layout_bg = parse_pptx_background(&root, &colors);
    let mut layout_elements = Vec::new();
    let mut layout_placeholders = Vec::new();
    if let Some(sp_tree) = root.child("cSld").and_then(|n| n.child("spTree")) {
        walk_pptx_template_tree(
            sp_tree,
            &mut layout_elements,
            &mut layout_placeholders,
            zip,
            &rels.by_id,
            &colors,
            master_phs,
        )?;
    }

    // Build ODF presentation-page-layout placeholders from resolved layout templates.
    let odf_placeholders: Vec<LayoutPlaceholder> = layout_placeholders
        .iter()
        .filter_map(|ph| {
            let frame = ph.rect.to_rect_opt()?;
            Some(LayoutPlaceholder {
                object: ooxml_ph_type_to_odf(ph.ph_type.as_deref()),
                idx: ph.idx,
                frame,
            })
        })
        .collect();
    registered_layouts.insert(
        layout_name.clone(),
        SlideLayout {
            name: layout_name.clone(),
            display_name,
            placeholders: odf_placeholders,
        },
    );

    // If the layout adds its own background, static shapes/images, or hides
    // master shapes, materialize a combined SlideMaster for this layout so ODP
    // readers (LibreOffice Impress) render both master and layout chrome.
    let master_name = if let Some(ref m) = master {
        if layout_bg.is_some() || !layout_elements.is_empty() || !show_master_sp {
            let combined_base = format!("{}_{}", m.name, layout_name);
            let combined_name = unique_name(&combined_base, registered_masters);
            let mut combined_elements = Vec::new();
            if show_master_sp {
                combined_elements.extend(m.elements.clone());
            }
            combined_elements.extend(layout_elements.clone());
            let combined_bg = layout_bg.clone().or_else(|| m.background.clone());
            registered_masters.insert(
                combined_name.clone(),
                SlideMaster {
                    name: combined_name.clone(),
                    background: combined_bg,
                    elements: combined_elements,
                },
            );
            combined_name
        } else {
            m.name.clone()
        }
    } else if layout_bg.is_some() || !layout_elements.is_empty() {
        let standalone_name = unique_name(&format!("Master_{layout_name}"), registered_masters);
        registered_masters.insert(
            standalone_name.clone(),
            SlideMaster {
                name: standalone_name.clone(),
                background: layout_bg.clone(),
                elements: layout_elements.clone(),
            },
        );
        standalone_name
    } else {
        "Default".to_string()
    };

    let parsed = ParsedLayout {
        layout_name,
        master_name,
        placeholders: layout_placeholders,
        master_path,
    };
    layout_cache.insert(layout_path.to_string(), parsed.clone());
    Ok(Some(parsed))
}

fn sanitize_odf_name(raw: &str) -> String {
    let mut out = String::new();
    for ch in raw.chars() {
        if ch.is_ascii_alphanumeric() || ch == '_' || ch == '-' {
            out.push(ch);
        } else if ch.is_whitespace() {
            out.push('_');
        }
    }
    out.trim_matches('_').to_string()
}

fn unique_name<V>(base: &str, map: &BTreeMap<String, V>) -> String {
    if !map.contains_key(base) {
        return base.to_string();
    }
    let mut n = 2usize;
    loop {
        let candidate = format!("{base}_{n}");
        if !map.contains_key(&candidate) {
            return candidate;
        }
        n += 1;
    }
}

fn ooxml_ph_type_to_odf(ph_type: Option<&str>) -> String {
    match ph_type.unwrap_or("") {
        "title" | "ctrTitle" => "title",
        "subTitle" => "subtitle",
        "body" | "obj" | "" => "outline",
        "pic" | "clipArt" => "graphic",
        "chart" => "chart",
        "tbl" => "table",
        "ftr" => "footer",
        "dt" => "date-time",
        "sldNum" => "page-number",
        _ => "object",
    }
    .to_string()
}

fn parse_theme_colors(zip: &ZipArchive, theme_path: &str) -> Result<BTreeMap<String, String>> {
    let root = parse_xml_document(&zip.read_string(theme_path)?)?;
    let mut schemes = Vec::new();
    root.descendants_named("clrScheme", &mut schemes);
    let mut map = BTreeMap::new();
    if let Some(scheme) = schemes.first() {
        for child in scheme.child_nodes() {
            let color = child
                .child("srgbClr")
                .and_then(|n| n.attr("val"))
                .or_else(|| child.child("sysClr").and_then(|n| n.attr("lastClr")))
                .and_then(normalize_hex_color);
            if let Some(hex) = color {
                map.insert(child.local_name().to_string(), hex);
            }
        }
    }
    Ok(map)
}

fn parse_clr_map(master_root: &XmlNode) -> BTreeMap<String, String> {
    let mut map = BTreeMap::new();
    if let Some(clr_map) = master_root.child("clrMap") {
        for (k, v) in &clr_map.attributes {
            let key = lo_core::local_name(k);
            if !key.is_empty() && !v.trim().is_empty() {
                map.insert(key.to_string(), v.trim().to_string());
            }
        }
    }
    map
}

fn parse_pptx_background(root: &XmlNode, colors: &ColorContext) -> Option<String> {
    let bg = root.child("cSld")?.child("bg")?;
    if let Some(bg_pr) = bg.child("bgPr") {
        if bg_pr.child("noFill").is_some() {
            return None;
        }
        if let Some(solid) = bg_pr.child("solidFill") {
            if let Some(color) = resolve_color(solid, colors) {
                return Some(color);
            }
        }
        if let Some(grad) = bg_pr.child("gradFill") {
            if let Some(gs_lst) = grad.child("gsLst") {
                for gs in gs_lst.children_named("gs") {
                    if let Some(color) = resolve_color(gs, colors) {
                        return Some(color);
                    }
                }
            }
        }
    }
    if let Some(bg_ref) = bg.child("bgRef") {
        if bg_ref.attr("idx") != Some("0") {
            if let Some(color) = resolve_color(bg_ref, colors) {
                return Some(color);
            }
        }
    }
    None
}

fn walk_pptx_template_tree(
    node: &XmlNode,
    elements: &mut Vec<SlideElement>,
    placeholders: &mut Vec<PlaceholderTemplate>,
    zip: &ZipArchive,
    relationships: &BTreeMap<String, String>,
    colors: &ColorContext,
    fallback_placeholders: &[PlaceholderTemplate],
) -> Result<()> {
    for child in node.child_nodes() {
        match child.local_name() {
            "sp" => {
                if let Some((ph_type, ph_idx)) = extract_placeholder_ref(child) {
                    let own_rect = parse_pptx_transform_opt(child);
                    let fallback = resolve_placeholder_template(
                        ph_type.as_deref(),
                        ph_idx,
                        fallback_placeholders,
                        &[],
                    );
                    let rect = match fallback {
                        Some(fb) => own_rect.merge(&fb.rect),
                        None => own_rect,
                    };
                    let mut tb_style = parse_pptx_textbox_style(child, colors);
                    if let Some(fb) = fallback {
                        if tb_style.background.is_empty() {
                            tb_style.background = fb.textbox_style.background.clone();
                        }
                        if tb_style.foreground.is_empty() {
                            tb_style.foreground = fb.textbox_style.foreground.clone();
                        }
                        if tb_style.font_size_pt.is_none() {
                            tb_style.font_size_pt = fb.textbox_style.font_size_pt;
                        }
                        if !tb_style.bold {
                            tb_style.bold = fb.textbox_style.bold;
                        }
                    }
                    placeholders.push(PlaceholderTemplate {
                        ph_type: ph_type.clone(),
                        idx: ph_idx,
                        rect: rect.clone(),
                        textbox_style: tb_style.clone(),
                    });

                    // Preserve literal master/layout footer/date text (excluding
                    // PowerPoint's boilerplate placeholder prompt strings).
                    if matches!(ph_type.as_deref(), Some("ftr" | "dt")) {
                        let paragraphs = child
                            .child("txBody")
                            .map(parse_pptx_text_body)
                            .unwrap_or_default();
                        let text = paragraphs.join("\n");
                        if !text.trim().is_empty() && !is_placeholder_prompt_text(&text) {
                            elements.push(SlideElement::TextBox(TextBox {
                                frame: rect.to_rect_or_default(),
                                text,
                                style: tb_style,
                            }));
                        }
                    }
                } else {
                    // Non-placeholder master/layout shape or text box (e.g.
                    // footer text box, header bar, divider line, decorative shape).
                    let rect = parse_pptx_transform_opt(child).to_rect_or_default();
                    let paragraphs = child
                        .child("txBody")
                        .map(parse_pptx_text_body)
                        .unwrap_or_default();
                    if !paragraphs.is_empty() {
                        elements.push(SlideElement::TextBox(TextBox {
                            frame: rect,
                            text: paragraphs.join("\n"),
                            style: parse_pptx_textbox_style(child, colors),
                        }));
                    } else if let Some(kind) = parse_pptx_shape_kind(child) {
                        elements.push(SlideElement::Shape(Shape {
                            frame: rect,
                            style: parse_pptx_shape_style(child, colors),
                            kind,
                        }));
                    }
                }
            }
            "grpSp" => {
                let start = elements.len();
                walk_pptx_template_tree(
                    child,
                    elements,
                    placeholders,
                    zip,
                    relationships,
                    colors,
                    fallback_placeholders,
                )?;
                crate::pictures::place_group(child, &mut elements[start..])?;
            }
            "pic" => {
                if let Some(image) = crate::pictures::load(child, zip, relationships, None)? {
                    elements.push(SlideElement::Image(image));
                }
            }
            "cxnSp" => {
                if let Some(line) = parse_pptx_connector(child, colors) {
                    elements.push(SlideElement::Shape(line));
                }
            }
            _ => {}
        }
    }
    Ok(())
}

fn is_placeholder_prompt_text(text: &str) -> bool {
    let lower = text.trim().to_ascii_lowercase();
    lower.starts_with("click to edit")
        || lower.starts_with("click to add")
        || matches!(
            lower.as_str(),
            "‹#›" | "<#>" | "<number>" | "‹date/time›" | "<date/time>" | "‹footer›" | "<footer>"
        )
}

fn extract_placeholder_ref(shape: &XmlNode) -> Option<(Option<String>, Option<u32>)> {
    let nv = shape
        .child("nvSpPr")
        .or_else(|| shape.child("nvPicPr"))
        .or_else(|| shape.child("nvGraphicFramePr"))?;
    let ph = nv.child("nvPr")?.child("ph")?;
    let ph_type = ph.attr("type").map(|s| s.trim().to_string()).filter(|s| !s.is_empty());
    let ph_idx = ph.attr("idx").and_then(|v| v.trim().parse::<u32>().ok());
    Some((ph_type, ph_idx))
}

fn resolve_placeholder_template<'a>(
    ph_type: Option<&str>,
    ph_idx: Option<u32>,
    layout_phs: &'a [PlaceholderTemplate],
    master_phs: &'a [PlaceholderTemplate],
) -> Option<&'a PlaceholderTemplate> {
    find_matching_placeholder(ph_type, ph_idx, layout_phs)
        .or_else(|| find_matching_placeholder(ph_type, ph_idx, master_phs))
}

fn find_matching_placeholder<'a>(
    ph_type: Option<&str>,
    ph_idx: Option<u32>,
    candidates: &'a [PlaceholderTemplate],
) -> Option<&'a PlaceholderTemplate> {
    if candidates.is_empty() {
        return None;
    }
    // 1. Exact (type, idx) match when both are specified.
    if let (Some(t), Some(i)) = (ph_type, ph_idx) {
        if let Some(found) = candidates
            .iter()
            .find(|c| c.ph_type.as_deref() == Some(t) && c.idx == Some(i))
        {
            return Some(found);
        }
    }
    // 2. Match by idx (e.g. slide `<p:ph idx="1"/>` inherits layout `<p:ph type="body" idx="1"/>`).
    if let Some(i) = ph_idx {
        if let Some(found) = candidates.iter().find(|c| c.idx == Some(i)) {
            return Some(found);
        }
    }
    // 3. Exact type match.
    if let Some(t) = ph_type {
        if let Some(found) = candidates.iter().find(|c| c.ph_type.as_deref() == Some(t)) {
            return Some(found);
        }
        // 4. Normalized equivalent type match (ctrTitle <-> title, obj <-> body).
        let equiv = match t {
            "ctrTitle" => Some("title"),
            "title" => Some("ctrTitle"),
            "obj" => Some("body"),
            "body" => Some("obj"),
            _ => None,
        };
        if let Some(eq) = equiv {
            if let Some(found) = candidates.iter().find(|c| c.ph_type.as_deref() == Some(eq)) {
                return Some(found);
            }
        }
    } else if ph_idx.is_none() {
        // Bare `<p:ph/>` defaults to body/obj placeholder per ECMA-376.
        if let Some(found) = candidates
            .iter()
            .find(|c| matches!(c.ph_type.as_deref(), Some("body" | "obj") | None))
        {
            return Some(found);
        }
    }
    None
}

/// Pull text out of `<a:tbl>` table cells embedded in a `<p:graphicFrame>`.
/// Returns one row per inner Vec.
fn collect_pptx_table_texts(slide_root: &XmlNode) -> Vec<Vec<String>> {
    let mut tables = Vec::new();
    walk_for_tables(slide_root, &mut tables);
    tables
}

fn walk_for_tables(node: &XmlNode, out: &mut Vec<Vec<String>>) {
    if node.local_name() == "tbl" {
        let mut rows: Vec<String> = Vec::new();
        for tr in node.children_named("tr") {
            let mut cells: Vec<String> = Vec::new();
            for tc in tr.children_named("tc") {
                let mut cell_text = String::new();
                let mut texts: Vec<String> = Vec::new();
                collect_text_nodes(tc, &mut texts);
                cell_text.push_str(&texts.join(" "));
                if !cell_text.trim().is_empty() {
                    cells.push(cell_text.trim().to_string());
                }
            }
            if !cells.is_empty() {
                rows.push(cells.join(" | "));
            }
        }
        if !rows.is_empty() {
            out.push(rows);
        }
    }
    for child in node.child_nodes() {
        walk_for_tables(child, out);
    }
}

#[derive(Default)]
struct OdpStyleMap {
    drawing_page_bg: BTreeMap<String, String>,
    graphic_fill: BTreeMap<String, String>,
    graphic_stroke: BTreeMap<String, String>,
    graphic_stroke_w: BTreeMap<String, u16>,
    text_color: BTreeMap<String, String>,
    text_size_pt: BTreeMap<String, f32>,
    text_bold: BTreeMap<String, bool>,
}

impl OdpStyleMap {
    fn absorb(&mut self, root: &XmlNode) {
        let mut style_nodes = Vec::new();
        root.descendants_named("style", &mut style_nodes);
        for style in style_nodes {
            let Some(name) = style.attr("name") else {
                continue;
            };
            let family = style.attr("family").unwrap_or("");
            match family {
                "drawing-page" => {
                    if let Some(props) = style.child("drawing-page-properties") {
                        if props.attr("fill") == Some("solid") {
                            if let Some(color) = props.attr("fill-color").and_then(normalize_hex_color) {
                                self.drawing_page_bg.insert(name.to_string(), color);
                            }
                        }
                    }
                }
                "graphic" => {
                    if let Some(props) = style.child("graphic-properties") {
                        if props.attr("fill") != Some("none") {
                            if let Some(color) = props.attr("fill-color").and_then(normalize_hex_color) {
                                self.graphic_fill.insert(name.to_string(), color);
                            }
                        }
                        if props.attr("stroke") != Some("none") {
                            if let Some(color) = props.attr("stroke-color").and_then(normalize_hex_color) {
                                self.graphic_stroke.insert(name.to_string(), color);
                            }
                            if let Some(w_mm) = parse_odf_len_mm(props.attr("stroke-width")) {
                                self.graphic_stroke_w
                                    .insert(name.to_string(), w_mm.round().clamp(0.0, 20.0) as u16);
                            }
                        }
                    }
                }
                "paragraph" | "text" => {
                    if let Some(props) = style.child("text-properties") {
                        if let Some(color) = props.attr("color").and_then(normalize_hex_color) {
                            self.text_color.insert(name.to_string(), color);
                        }
                        if let Some(sz) = props
                            .attr("font-size")
                            .and_then(|v| v.trim().strip_suffix("pt"))
                            .and_then(|v| v.parse::<f32>().ok())
                            .filter(|v| v.is_finite() && *v > 0.0)
                        {
                            self.text_size_pt.insert(name.to_string(), sz);
                        }
                        if props.attr("font-weight") == Some("bold") {
                            self.text_bold.insert(name.to_string(), true);
                        }
                    }
                }
                _ => {}
            }
        }
    }
}

pub fn from_odp_bytes(title: impl Into<String>, bytes: &[u8]) -> Result<Presentation> {
    let title = title.into();
    let zip = ZipArchive::new(bytes)?;
    let content = parse_xml_document(&zip.read_string("content.xml")?)?;
    let body = content
        .child("body")
        .ok_or_else(|| LoError::Parse("content.xml missing office:body".to_string()))?;
    let presentation = body
        .child("presentation")
        .ok_or_else(|| LoError::Parse("content.xml missing office:presentation".to_string()))?;

    let mut deck = Presentation::new(title);
    let mut style_map = OdpStyleMap::default();

    if zip.contains("styles.xml") {
        if let Ok(styles_doc) = parse_xml_document(&zip.read_string("styles.xml")?) {
            style_map.absorb(&styles_doc);

            // Page size from first <style:page-layout-properties>.
            let mut pl_props = Vec::new();
            styles_doc.descendants_named("page-layout-properties", &mut pl_props);
            if let Some(props) = pl_props.first() {
                if let (Some(w), Some(h)) = (
                    parse_odf_len_mm(props.attr("page-width")),
                    parse_odf_len_mm(props.attr("page-height")),
                ) {
                    if w >= 50.0 && h >= 50.0 {
                        deck.page_size = Size::new(Length::mm(w), Length::mm(h));
                    }
                }
            }

            // Presentation page layouts.
            let mut layout_nodes = Vec::new();
            styles_doc.descendants_named("presentation-page-layout", &mut layout_nodes);
            for layout_node in layout_nodes {
                let Some(name) = layout_node.attr("name") else {
                    continue;
                };
                let mut placeholders = Vec::new();
                for ph in layout_node.children_named("placeholder") {
                    let object = ph.attr("object").unwrap_or("object").to_string();
                    let x = parse_odf_len_mm(ph.attr("x")).unwrap_or(0.0);
                    let y = parse_odf_len_mm(ph.attr("y")).unwrap_or(0.0);
                    let w = parse_odf_len_mm(ph.attr("width")).unwrap_or(0.0);
                    let h = parse_odf_len_mm(ph.attr("height")).unwrap_or(0.0);
                    if w > 0.0 && h > 0.0 {
                        placeholders.push(LayoutPlaceholder {
                            object,
                            idx: None,
                            frame: Rect::new(
                                Length::mm(x),
                                Length::mm(y),
                                Length::mm(w),
                                Length::mm(h),
                            ),
                        });
                    }
                }
                deck.layouts.push(SlideLayout {
                    name: name.to_string(),
                    display_name: name.to_string(),
                    placeholders,
                });
            }

            // Master pages.
            let mut master_nodes = Vec::new();
            styles_doc.descendants_named("master-page", &mut master_nodes);
            for master_node in master_nodes {
                let Some(name) = master_node.attr("name") else {
                    continue;
                };
                let background = master_node
                    .attr("style-name")
                    .and_then(|s| style_map.drawing_page_bg.get(s))
                    .cloned();
                let mut elements = Vec::new();
                let mut dummy_name = String::new();
                parse_odp_container_elements(
                    master_node,
                    &mut elements,
                    &mut dummy_name,
                    &zip,
                    &style_map,
                );
                deck.masters.push(SlideMaster {
                    name: name.to_string(),
                    background,
                    elements,
                });
            }
        }
    }

    style_map.absorb(&content);

    for page in presentation.children_named("page") {
        deck.slides.push(parse_odp_slide(page, &zip, &style_map));
    }
    if deck.slides.is_empty() {
        deck.slides.push(Slide::default());
    }
    Ok(deck)
}

// ---------------------------------------------------------------------------

fn parse_relationships_set(zip: &ZipArchive, part: &str) -> Result<RelationshipSet> {
    let rels_path = rels_path_for(part);
    if !zip.contains(&rels_path) {
        return Ok(RelationshipSet {
            by_id: BTreeMap::new(),
            by_type: Vec::new(),
        });
    }
    let root = parse_xml_document(&zip.read_string(&rels_path)?)?;
    let mut by_id = BTreeMap::new();
    let mut by_type = Vec::new();
    for rel in root.children_named("Relationship") {
        if let (Some(id), Some(target)) = (rel.attr("Id"), rel.attr("Target")) {
            let resolved = resolve_part_target(part, target);
            if let Some(rel_type) = rel.attr("Type") {
                by_type.push((rel_type.to_string(), resolved.clone()));
            }
            by_id.insert(id.to_string(), resolved);
        }
    }
    Ok(RelationshipSet { by_id, by_type })
}

fn load_pptx_notes(zip: &ZipArchive, slide_rels: &BTreeMap<String, String>) -> Result<Vec<String>> {
    let notes_target = slide_rels
        .values()
        .find(|path| path.contains("notesSlides/"))
        .cloned();
    let Some(notes_target) = notes_target else {
        return Ok(Vec::new());
    };
    if !zip.contains(&notes_target) {
        return Ok(Vec::new());
    }
    let root = parse_xml_document(&zip.read_string(&notes_target)?)?;
    let mut texts = Vec::new();
    collect_text_nodes(&root, &mut texts);
    Ok(texts
        .into_iter()
        .filter(|text| !text.trim().is_empty())
        .collect())
}

fn collect_text_nodes(node: &XmlNode, out: &mut Vec<String>) {
    if node.local_name() == "t" {
        out.push(node.text_content());
    }
    for child in node.child_nodes() {
        collect_text_nodes(child, out);
    }
}

#[allow(clippy::too_many_arguments)]
fn parse_pptx_slide(
    root: &XmlNode,
    notes: Vec<String>,
    chart_texts: Vec<Vec<String>>,
    table_texts: Vec<Vec<String>>,
    zip: &ZipArchive,
    relationships: &BTreeMap<String, String>,
    colors: &ColorContext,
    layout_phs: &[PlaceholderTemplate],
    master_phs: &[PlaceholderTemplate],
) -> Result<Slide> {
    let mut slide = Slide {
        name: "Slide".to_string(),
        notes,
        ..Slide::default()
    };
    let mut title_set = false;
    if let Some(sp_tree) = root.child("cSld").and_then(|node| node.child("spTree")) {
        walk_pptx_sp_tree(
            sp_tree,
            &mut slide,
            &mut title_set,
            zip,
            relationships,
            colors,
            layout_phs,
            master_phs,
        )?;
    }

    // Hand chart tokens to the PDF/raster backends via `slide.chart_tokens`
    // — they each render the tokens at explicit positions so single-digit
    // axis tick labels survive `pdftotext` extraction without the textbox
    // wrap dropping the inter-token spaces.
    for row in chart_texts.iter() {
        if !title_set {
            if let Some(title) = chart_row_title(row) {
                slide.name = title;
                title_set = true;
            } else if let Some(first) = row.first() {
                if !first.starts_with("__LO_") {
                    slide.name = first.clone();
                    title_set = true;
                }
            }
        }
        slide.chart_tokens.push(row.clone());
    }

    // Inject table text as additional chart token rows so the renderer's
    // PDF text layer contains all cells (PowerPoint a:tbl elements).
    for rows in table_texts.iter() {
        slide.chart_tokens.push(rows.clone());
    }

    if !title_set {
        if let Some(SlideElement::TextBox(text_box)) = slide.elements.first() {
            slide.name = text_box.text.lines().next().unwrap_or("Slide").to_string();
        }
    }
    Ok(slide)
}

/// Recursively walk a `<p:spTree>` (or nested `<p:grpSp>`) collecting
/// shapes, group shapes, pictures, and graphic frames into the slide.
#[allow(clippy::too_many_arguments)]
fn walk_pptx_sp_tree(
    node: &XmlNode,
    slide: &mut Slide,
    title_set: &mut bool,
    zip: &ZipArchive,
    relationships: &BTreeMap<String, String>,
    colors: &ColorContext,
    layout_phs: &[PlaceholderTemplate],
    master_phs: &[PlaceholderTemplate],
) -> Result<()> {
    for child in node.child_nodes() {
        match child.local_name() {
            "sp" => {
                parse_pptx_shape_into(child, slide, title_set, colors, layout_phs, master_phs)
            }
            "cxnSp" => {
                if let Some(line) = parse_pptx_connector(child, colors) {
                    slide.elements.push(SlideElement::Shape(line));
                }
            }
            "grpSp" => {
                let start = slide.elements.len();
                walk_pptx_sp_tree(
                    child,
                    slide,
                    title_set,
                    zip,
                    relationships,
                    colors,
                    layout_phs,
                    master_phs,
                )?;
                crate::pictures::place_group(child, &mut slide.elements[start..])?;
            }
            "pic" => {
                let fallback_frame = extract_placeholder_ref(child)
                    .and_then(|(ph_type, ph_idx)| {
                        resolve_placeholder_template(
                            ph_type.as_deref(),
                            ph_idx,
                            layout_phs,
                            master_phs,
                        )
                    })
                    .and_then(|ph| ph.rect.to_rect_opt());
                if let Some(image) =
                    crate::pictures::load(child, zip, relationships, fallback_frame)?
                {
                    slide.elements.push(SlideElement::Image(image));
                }
            }
            "graphicFrame" => {
                if graphic_frame_has_chart(child) {
                    continue;
                }
                // Capture text inside non-chart table/diagram frames generically
                let mut texts: Vec<String> = Vec::new();
                collect_text_nodes(child, &mut texts);
                let text: String = texts
                    .into_iter()
                    .filter(|s| !s.trim().is_empty())
                    .collect::<Vec<_>>()
                    .join("\n");
                if !text.is_empty() {
                    let (x_mm, y_mm, w_mm, h_mm) = parse_pptx_transform(child);
                    slide.elements.push(SlideElement::TextBox(TextBox {
                        frame: Rect::new(
                            Length::mm(x_mm),
                            Length::mm(y_mm),
                            Length::mm(w_mm.max(80.0)),
                            Length::mm(h_mm.max(20.0)),
                        ),
                        text,
                        style: TextBoxStyle::default(),
                    }));
                }
            }
            _ => {}
        }
    }
    Ok(())
}

fn parse_pptx_shape_into(
    shape: &XmlNode,
    slide: &mut Slide,
    title_set: &mut bool,
    colors: &ColorContext,
    layout_phs: &[PlaceholderTemplate],
    master_phs: &[PlaceholderTemplate],
) {
    let ph_ref = extract_placeholder_ref(shape);
    let placeholder = ph_ref
        .as_ref()
        .and_then(|(t, _)| t.as_deref())
        .unwrap_or("");

    let own_rect = parse_pptx_transform_opt(shape);
    let inherited_ph = ph_ref.as_ref().and_then(|(ph_type, ph_idx)| {
        resolve_placeholder_template(ph_type.as_deref(), *ph_idx, layout_phs, master_phs)
    });
    let frame = match inherited_ph {
        Some(ph) => own_rect.merge(&ph.rect).to_rect_or_default(),
        None => own_rect.to_rect_or_default(),
    };

    let paragraphs = shape
        .child("txBody")
        .map(parse_pptx_text_body)
        .unwrap_or_default();
    let mut textbox_style = parse_pptx_textbox_style(shape, colors);
    if let Some(ph) = inherited_ph {
        if textbox_style.background.is_empty() {
            textbox_style.background = ph.textbox_style.background.clone();
        }
        if textbox_style.foreground.is_empty() {
            textbox_style.foreground = ph.textbox_style.foreground.clone();
        }
        if textbox_style.font_size_pt.is_none() {
            textbox_style.font_size_pt = ph.textbox_style.font_size_pt;
        }
        if !textbox_style.bold {
            textbox_style.bold = ph.textbox_style.bold;
        }
        if !textbox_style.italic {
            textbox_style.italic = ph.textbox_style.italic;
        }
        if textbox_style.rtl.is_none() {
            textbox_style.rtl = ph.textbox_style.rtl;
            if textbox_style.alignment == Alignment::Start
                && ph.textbox_style.alignment != Alignment::Start
            {
                textbox_style.alignment = ph.textbox_style.alignment.clone();
            }
        }
    }
    if matches!(placeholder, "title" | "ctrTitle" | "subTitle") && !paragraphs.is_empty() {
        slide.name = paragraphs.join(" ");
        *title_set = true;
        slide.elements.push(SlideElement::TextBox(TextBox {
            frame,
            text: paragraphs.join("\n"),
            style: textbox_style,
        }));
        return;
    }
    if !paragraphs.is_empty() {
        slide.elements.push(SlideElement::TextBox(TextBox {
            frame,
            text: paragraphs.join("\n"),
            style: textbox_style,
        }));
        return;
    }
    if let Some(shape_kind) = parse_pptx_shape_kind(shape) {
        slide.elements.push(SlideElement::Shape(Shape {
            frame,
            style: parse_pptx_shape_style(shape, colors),
            kind: shape_kind,
        }));
    }
}

fn normalize_hex_color(raw: &str) -> Option<String> {
    let trimmed = raw.trim().trim_start_matches('#');
    if trimmed.len() == 6 && trimmed.bytes().all(|b| b.is_ascii_hexdigit()) {
        return Some(format!("#{}", trimmed.to_ascii_lowercase()));
    }
    None
}

fn apply_color_modifiers(hex: &str, color_node: &XmlNode) -> String {
    let trimmed = hex.trim_start_matches('#');
    let (Ok(r), Ok(g), Ok(b)) = (
        u8::from_str_radix(&trimmed[0..2], 16),
        u8::from_str_radix(&trimmed[2..4], 16),
        u8::from_str_radix(&trimmed[4..6], 16),
    ) else {
        return hex.to_string();
    };
    let mut rf = r as f32 / 255.0;
    let mut gf = g as f32 / 255.0;
    let mut bf = b as f32 / 255.0;

    if let Some(tint) = color_node
        .child("tint")
        .and_then(|n| n.attr("val"))
        .and_then(|v| v.parse::<f32>().ok())
    {
        let t = (tint / 100_000.0).clamp(0.0, 1.0);
        rf = rf * t + (1.0 - t);
        gf = gf * t + (1.0 - t);
        bf = bf * t + (1.0 - t);
    }
    if let Some(shade) = color_node
        .child("shade")
        .and_then(|n| n.attr("val"))
        .and_then(|v| v.parse::<f32>().ok())
    {
        let s = (shade / 100_000.0).clamp(0.0, 1.0);
        rf *= s;
        gf *= s;
        bf *= s;
    }
    if let Some(lum_mod) = color_node
        .child("lumMod")
        .and_then(|n| n.attr("val"))
        .and_then(|v| v.parse::<f32>().ok())
    {
        let m = (lum_mod / 100_000.0).clamp(0.0, 2.0);
        let o = color_node
            .child("lumOff")
            .and_then(|n| n.attr("val"))
            .and_then(|v| v.parse::<f32>().ok())
            .map(|v| v / 100_000.0)
            .unwrap_or(0.0);
        rf = (rf * m + o).clamp(0.0, 1.0);
        gf = (gf * m + o).clamp(0.0, 1.0);
        bf = (bf * m + o).clamp(0.0, 1.0);
    }

    format!(
        "#{:02x}{:02x}{:02x}",
        (rf * 255.0).round().clamp(0.0, 255.0) as u8,
        (gf * 255.0).round().clamp(0.0, 255.0) as u8,
        (bf * 255.0).round().clamp(0.0, 255.0) as u8,
    )
}

fn resolve_color(node: &XmlNode, colors: &ColorContext) -> Option<String> {
    if let Some(srgb_node) = node.child("srgbClr") {
        if let Some(hex) = srgb_node.attr("val").and_then(normalize_hex_color) {
            return Some(apply_color_modifiers(&hex, srgb_node));
        }
    }
    if let Some(scheme_node) = node.child("schemeClr") {
        if let Some(name) = scheme_node.attr("val") {
            if let Some(hex) = colors.resolve_scheme(name) {
                return Some(apply_color_modifiers(&hex, scheme_node));
            }
        }
    }
    if let Some(sys_node) = node.child("sysClr") {
        if let Some(hex) = sys_node.attr("lastClr").and_then(normalize_hex_color) {
            return Some(apply_color_modifiers(&hex, sys_node));
        }
    }
    None
}

fn parse_pptx_connector(cxn: &XmlNode, colors: &ColorContext) -> Option<Shape> {
    let sp_pr = cxn.child("spPr")?;
    let xfrm = sp_pr.child("xfrm")?;
    let rect = parse_pptx_transform_opt(cxn);
    let (Some(x), Some(y), Some(w), Some(h)) = (rect.x, rect.y, rect.w, rect.h) else {
        return None;
    };
    let style = parse_pptx_shape_style(cxn, colors);
    if style.stroke.is_empty() {
        return None;
    }
    let flip_h = matches!(xfrm.attr("flipH"), Some("1" | "true"));
    let flip_v = matches!(xfrm.attr("flipV"), Some("1" | "true"));
    let (x1, dx) = if flip_h { (x + w, -w) } else { (x, w) };
    let (y1, dy) = if flip_v { (y + h, -h) } else { (y, h) };
    Some(Shape {
        frame: Rect::new(
            Length::mm(x1),
            Length::mm(y1),
            Length::mm(dx),
            Length::mm(dy),
        ),
        style,
        kind: ShapeKind::Line,
    })
}

fn parse_pptx_shape_style(shape: &XmlNode, colors: &ColorContext) -> ShapeStyle {
    let mut style = ShapeStyle::default();
    if let Some(sp_pr) = shape.child("spPr") {
        if sp_pr.child("noFill").is_none() {
            if let Some(fill) = sp_pr.child("solidFill").and_then(|n| resolve_color(n, colors)) {
                style.fill = fill;
            }
        }
        if let Some(ln) = sp_pr.child("ln") {
            if ln.child("noFill").is_none() {
                if let Some(stroke) = ln.child("solidFill").and_then(|n| resolve_color(n, colors)) {
                    style.stroke = stroke;
                }
                if let Some(w) = ln.attr("w").and_then(|v| v.parse::<f32>().ok()) {
                    style.stroke_width_mm = (w / 36_000.0).round().clamp(0.0, 20.0) as u16;
                }
            }
        }
    }
    style
}

fn parse_pptx_textbox_style(shape: &XmlNode, colors: &ColorContext) -> TextBoxStyle {
    let mut style = TextBoxStyle::default();
    if let Some(sp_pr) = shape.child("spPr") {
        if sp_pr.child("noFill").is_none() {
            if let Some(fill) = sp_pr.child("solidFill").and_then(|n| resolve_color(n, colors)) {
                style.background = fill;
            }
        }
        if let Some(ln) = sp_pr.child("ln") {
            if ln.child("noFill").is_none() {
                if let Some(stroke) = ln.child("solidFill").and_then(|n| resolve_color(n, colors)) {
                    style.stroke = stroke;
                    style.stroke_width_pt = ln
                        .attr("w")
                        .and_then(|v| v.parse::<f32>().ok())
                        .map(|v| (v / 12_700.0).clamp(0.4, 24.0))
                        .unwrap_or(0.75);
                }
            }
        }
        if matches!(
            sp_pr
                .child("prstGeom")
                .and_then(|geom| geom.attr("prst")),
            Some("ellipse")
        ) {
            style.shape = TextBoxShape::Ellipse;
        }
    }

    if let Some(tx_body) = shape.child("txBody") {
        if let Some(body_pr) = tx_body.child("bodyPr") {
            style.vertical_alignment = match body_pr.attr("anchor") {
                Some("ctr") => VerticalAlignment::Middle,
                Some("b") => VerticalAlignment::Bottom,
                _ => VerticalAlignment::Top,
            };
            let parse_ins = |key: &str| {
                body_pr
                    .attr(key)
                    .and_then(|v| v.parse::<f32>().ok())
                    .map(|v| (v / 12_700.0).max(0.0))
            };
            if body_pr.attr("lIns").is_some()
                || body_pr.attr("rIns").is_some()
                || body_pr.attr("tIns").is_some()
                || body_pr.attr("bIns").is_some()
            {
                let l = parse_ins("lIns").unwrap_or(7.2);
                let r = parse_ins("rIns").unwrap_or(7.2);
                let t = parse_ins("tIns").unwrap_or(3.6);
                let b = parse_ins("bIns").unwrap_or(3.6);
                style.insets_pt = Some((l, r, t, b));
            }
        }

        // Parse paragraph alignment, RTL direction, line spacing, and paragraph spacing
        // from the first non-empty paragraph (or first paragraph if all empty).
        let mut explicit_align: Option<Alignment> = None;
        for p in tx_body.children_named("p") {
            if let Some(p_pr) = p.child("pPr") {
                if explicit_align.is_none() {
                    explicit_align = match p_pr.attr("algn") {
                        Some("l") => Some(Alignment::Start),
                        Some("ctr") => Some(Alignment::Center),
                        Some("r") => Some(Alignment::End),
                        Some("just") => Some(Alignment::Justify),
                        _ => None,
                    };
                }
                if style.rtl.is_none() {
                    style.rtl = match p_pr.attr("rtl") {
                        Some("1" | "true") => Some(true),
                        Some("0" | "false") => Some(false),
                        _ => None,
                    };
                }
                if style.line_spacing.is_none() {
                    style.line_spacing = p_pr
                        .child("lnSpc")
                        .and_then(|ls| ls.child("spcPct"))
                        .and_then(|pct| pct.attr("val"))
                        .and_then(|v| v.parse::<f32>().ok())
                        .map(|v| (v / 100_000.0).clamp(0.85, 2.5));
                }
                if style.space_after_pt == 0.0 {
                    if let Some(pts) = p_pr
                        .child("spcAft")
                        .and_then(|sa| sa.child("spcPts"))
                        .and_then(|sp| sp.attr("val"))
                        .and_then(|v| v.parse::<f32>().ok())
                        .map(|v| (v / 100.0).clamp(0.0, 48.0))
                    {
                        style.space_after_pt = pts;
                    }
                }
            }
        }
        if let Some(align) = explicit_align {
            style.alignment = align;
        } else if style.rtl == Some(true) {
            style.alignment = Alignment::End;
        }

        // Choose the dominant text run (by alphanumeric content length, falling back
        // to non-whitespace length) so decorative bullet runs like `● ` do not hijack
        // the foreground color or font size of the entire textbox.
        let mut run_candidates: Vec<(usize, usize, &XmlNode)> = Vec::new();
        for p in tx_body.children_named("p") {
            for r in p.children_named("r").chain(p.children_named("fld")) {
                let Some(rpr) = r.child("rPr") else {
                    continue;
                };
                let text = r
                    .child("t")
                    .map(|t| t.text_content())
                    .unwrap_or_default();
                let alnum_len = text.chars().filter(|c| c.is_alphanumeric()).count();
                let non_ws_len = text.chars().filter(|c| !c.is_whitespace()).count();
                run_candidates.push((alnum_len, non_ws_len, rpr));
            }
        }
        run_candidates.sort_by(|a, b| b.0.cmp(&a.0).then_with(|| b.1.cmp(&a.1)));

        for (_, _, rpr) in &run_candidates {
            apply_rpr_to_textbox_style(&mut style, rpr, colors);
        }

        if style.foreground.is_empty() || style.font_size_pt.is_none() || !style.bold {
            let mut rprs = Vec::new();
            tx_body.descendants_named("rPr", &mut rprs);
            for rpr in &rprs {
                apply_rpr_to_textbox_style(&mut style, rpr, colors);
            }
        }
        if style.foreground.is_empty() || style.font_size_pt.is_none() || !style.bold {
            let mut def_rprs = Vec::new();
            tx_body.descendants_named("defRPr", &mut def_rprs);
            for rpr in &def_rprs {
                apply_rpr_to_textbox_style(&mut style, rpr, colors);
            }
        }
    }
    if style.foreground.is_empty() {
        if let Some(font_ref) = shape.child("style").and_then(|s| s.child("fontRef")) {
            if let Some(fg) = resolve_color(font_ref, colors) {
                style.foreground = fg;
            }
        }
    }
    style
}

fn apply_rpr_to_textbox_style(
    style: &mut TextBoxStyle,
    rpr: &XmlNode,
    colors: &ColorContext,
) {
    if style.foreground.is_empty() {
        if let Some(fg) = rpr.child("solidFill").and_then(|n| resolve_color(n, colors)) {
            style.foreground = fg;
        }
    }
    if style.font_size_pt.is_none() {
        if let Some(sz) = rpr
            .attr("sz")
            .and_then(|v| v.parse::<f32>().ok())
            .map(|v| v / 100.0)
            .filter(|v| v.is_finite() && *v >= 4.0 && *v <= 200.0)
        {
            style.font_size_pt = Some(sz);
        }
    }
    if !style.bold && matches!(rpr.attr("b"), Some("1" | "true")) {
        style.bold = true;
    }
    if !style.italic && matches!(rpr.attr("i"), Some("1" | "true")) {
        style.italic = true;
    }
}

fn parse_pptx_transform_opt(shape: &XmlNode) -> PartialRect {
    let xfrm = shape
        .child("spPr")
        .and_then(|node| node.child("xfrm"))
        .or_else(|| shape.child("xfrm"));
    let off = xfrm.and_then(|node| node.child("off"));
    let ext = xfrm.and_then(|node| node.child("ext"));
    // EMUs to mm: 1 EMU = 1/360_000 cm = 1/36_000 mm
    let to_mm = |v: f32| v / 36_000.0;
    PartialRect {
        x: off
            .and_then(|node| node.attr("x"))
            .and_then(|v| v.parse::<f32>().ok())
            .map(to_mm),
        y: off
            .and_then(|node| node.attr("y"))
            .and_then(|v| v.parse::<f32>().ok())
            .map(to_mm),
        w: ext
            .and_then(|node| node.attr("cx"))
            .and_then(|v| v.parse::<f32>().ok())
            .map(to_mm),
        h: ext
            .and_then(|node| node.attr("cy"))
            .and_then(|v| v.parse::<f32>().ok())
            .map(to_mm),
    }
}

fn parse_pptx_transform(shape: &XmlNode) -> (f32, f32, f32, f32) {
    let r = parse_pptx_transform_opt(shape);
    (
        r.x.unwrap_or(0.0),
        r.y.unwrap_or(0.0),
        r.w.unwrap_or(80.0),
        r.h.unwrap_or(20.0),
    )
}

fn parse_pptx_text_body(body: &XmlNode) -> Vec<String> {
    let mut paragraphs = Vec::new();
    for paragraph in body.children_named("p") {
        let text = collect_paragraph_text(paragraph);
        let trimmed = text.trim();
        if !trimmed.is_empty() {
            let bullet = paragraph
                .child("pPr")
                .filter(|p_pr| p_pr.child("buNone").is_none())
                .and_then(|p_pr| p_pr.child("buChar"))
                .and_then(|b| b.attr("char"))
                .filter(|c| !c.is_empty());
            if let Some(ch) = bullet {
                paragraphs.push(format!("{ch} {trimmed}"));
            } else {
                paragraphs.push(trimmed.to_string());
            }
        }
    }
    paragraphs
}

fn collect_paragraph_text(node: &XmlNode) -> String {
    let mut out = String::new();
    for item in &node.items {
        match item {
            XmlItem::Text(text) => out.push_str(text),
            XmlItem::Node(child) => match child.local_name() {
                "t" => out.push_str(&child.text_content()),
                "br" => out.push('\n'),
                _ => out.push_str(&collect_paragraph_text(child)),
            },
        }
    }
    out
}

fn parse_pptx_shape_kind(shape: &XmlNode) -> Option<ShapeKind> {
    let prst = shape
        .child("spPr")
        .and_then(|node| node.child("prstGeom"))
        .and_then(|node| node.attr("prst"))
        .unwrap_or("");
    match prst {
        "ellipse" => Some(ShapeKind::Ellipse),
        "line" | "straightConnector1" => Some(ShapeKind::Line),
        "rect" | "roundRect" | "triangle" | "diamond" => Some(ShapeKind::Rectangle),
        _ => None,
    }
}

fn parse_odp_slide(page: &XmlNode, zip: &ZipArchive, styles: &OdpStyleMap) -> Slide {
    let mut slide = Slide {
        name: page.attr("name").unwrap_or("Slide").to_string(),
        master_name: page.attr("master-page-name").unwrap_or("").to_string(),
        layout_name: page
            .attr("presentation-page-layout-name")
            .filter(|s| !s.is_empty())
            .map(str::to_string),
        background: page
            .attr("style-name")
            .and_then(|s| styles.drawing_page_bg.get(s))
            .cloned(),
        ..Slide::default()
    };
    parse_odp_container_elements(page, &mut slide.elements, &mut slide.name, zip, styles);
    if let Some(notes_node) = page.child("notes") {
        for p in notes_node.children_named("p") {
            let text = p.text_content();
            if !text.trim().is_empty() {
                slide.notes.push(text.trim().to_string());
            }
        }
    }
    slide
}

fn parse_odp_shape_style(node: &XmlNode, styles: &OdpStyleMap) -> ShapeStyle {
    let mut style = ShapeStyle::default();
    if let Some(style_name) = node.attr("style-name") {
        if let Some(fill) = styles.graphic_fill.get(style_name) {
            style.fill = fill.clone();
        }
        if let Some(stroke) = styles.graphic_stroke.get(style_name) {
            style.stroke = stroke.clone();
        }
        if let Some(w) = styles.graphic_stroke_w.get(style_name) {
            style.stroke_width_mm = *w;
        }
    }
    if let Some(fill) = node.attr("fill-color").and_then(normalize_hex_color) {
        style.fill = fill;
    }
    if let Some(stroke) = node.attr("stroke-color").and_then(normalize_hex_color) {
        style.stroke = stroke;
    }
    style
}

fn parse_odp_container_elements(
    container: &XmlNode,
    elements: &mut Vec<SlideElement>,
    slide_name: &mut String,
    zip: &ZipArchive,
    styles: &OdpStyleMap,
) {
    for item in &container.items {
        let XmlItem::Node(node) = item else {
            continue;
        };
        match node.local_name() {
            "frame" => parse_odp_frame(node, elements, slide_name, zip, styles),
            "ellipse" => elements.push(SlideElement::Shape(Shape {
                kind: ShapeKind::Ellipse,
                frame: Rect::new(
                    Length::mm(parse_odf_len_mm(node.attr("x")).unwrap_or(0.0)),
                    Length::mm(parse_odf_len_mm(node.attr("y")).unwrap_or(0.0)),
                    Length::mm(parse_odf_len_mm(node.attr("width")).unwrap_or(40.0)),
                    Length::mm(parse_odf_len_mm(node.attr("height")).unwrap_or(25.0)),
                ),
                style: parse_odp_shape_style(node, styles),
            })),
            "line" => {
                let x1 = parse_odf_len_mm(node.attr("x1")).unwrap_or(0.0);
                let y1 = parse_odf_len_mm(node.attr("y1")).unwrap_or(0.0);
                let x2 = parse_odf_len_mm(node.attr("x2")).unwrap_or(0.0);
                let y2 = parse_odf_len_mm(node.attr("y2")).unwrap_or(0.0);
                elements.push(SlideElement::Shape(Shape {
                    kind: ShapeKind::Line,
                    frame: Rect::new(
                        Length::mm(x1),
                        Length::mm(y1),
                        Length::mm(x2 - x1),
                        Length::mm(y2 - y1),
                    ),
                    style: parse_odp_shape_style(node, styles),
                }));
            }
            "custom-shape" | "rect" => elements.push(SlideElement::Shape(Shape {
                kind: ShapeKind::Rectangle,
                frame: Rect::new(
                    Length::mm(parse_odf_len_mm(node.attr("x")).unwrap_or(0.0)),
                    Length::mm(parse_odf_len_mm(node.attr("y")).unwrap_or(0.0)),
                    Length::mm(parse_odf_len_mm(node.attr("width")).unwrap_or(40.0)),
                    Length::mm(parse_odf_len_mm(node.attr("height")).unwrap_or(25.0)),
                ),
                style: parse_odp_shape_style(node, styles),
            })),
            _ => {}
        }
    }
}

fn parse_odp_frame(
    frame: &XmlNode,
    elements: &mut Vec<SlideElement>,
    slide_name: &mut String,
    zip: &ZipArchive,
    styles: &OdpStyleMap,
) {
    let x = parse_odf_len_mm(frame.attr("x")).unwrap_or(0.0);
    let y = parse_odf_len_mm(frame.attr("y")).unwrap_or(0.0);
    let width = parse_odf_len_mm(frame.attr("width")).unwrap_or(60.0);
    let height = parse_odf_len_mm(frame.attr("height")).unwrap_or(20.0);
    let rect = Rect::new(
        Length::mm(x),
        Length::mm(y),
        Length::mm(width),
        Length::mm(height),
    );
    if let Some(image_node) = frame.child("image") {
        if let Some(href) = image_node.attr("href") {
            let path = href.trim_start_matches("./");
            if zip.contains(path) {
                if let Ok(data) = zip.read(path) {
                    let name = path.rsplit('/').next().unwrap_or(path).to_string();
                    let mime_type = if name.ends_with(".jpg") || name.ends_with(".jpeg") {
                        "image/jpeg"
                    } else if name.ends_with(".webp") {
                        "image/webp"
                    } else {
                        "image/png"
                    }
                    .to_string();
                    elements.push(SlideElement::Image(ImageElement {
                        name,
                        mime_type,
                        data,
                        frame: rect,
                        alt: String::new(),
                    }));
                }
            }
        }
        return;
    }
    let Some(text_box) = frame.child("text-box") else {
        return;
    };
    let mut paragraphs = Vec::new();
    let mut foreground = String::new();
    let mut font_size_pt: Option<f32> = None;
    let mut bold = false;
    for child in text_box.child_nodes() {
        match child.local_name() {
            "p" | "h" => {
                if let Some(sn) = child.attr("style-name") {
                    if foreground.is_empty() {
                        if let Some(color) = styles.text_color.get(sn) {
                            foreground = color.clone();
                        }
                    }
                    if font_size_pt.is_none() {
                        font_size_pt = styles.text_size_pt.get(sn).copied();
                    }
                    if !bold && styles.text_bold.get(sn).copied().unwrap_or(false) {
                        bold = true;
                    }
                }
                let text = child.text_content();
                if !text.trim().is_empty() {
                    paragraphs.push(text);
                }
            }
            "list" => {
                for item in child.children_named("list-item") {
                    for p in item.children_named("p") {
                        if let Some(sn) = p.attr("style-name") {
                            if foreground.is_empty() {
                                if let Some(color) = styles.text_color.get(sn) {
                                    foreground = color.clone();
                                }
                            }
                            if font_size_pt.is_none() {
                                font_size_pt = styles.text_size_pt.get(sn).copied();
                            }
                            if !bold && styles.text_bold.get(sn).copied().unwrap_or(false) {
                                bold = true;
                            }
                        }
                        let text = p.text_content();
                        if !text.trim().is_empty() {
                            paragraphs.push(format!("• {text}"));
                        }
                    }
                }
            }
            _ => {}
        }
    }
    if paragraphs.is_empty() {
        return;
    }
    if elements.is_empty() && !slide_name.is_empty() {
        *slide_name = paragraphs[0].clone();
    }
    let background = frame
        .attr("style-name")
        .and_then(|s| styles.graphic_fill.get(s))
        .cloned()
        .unwrap_or_default();
    let mut style = TextBoxStyle::default();
    style.background = background;
    style.foreground = foreground;
    style.font_size_pt = font_size_pt;
    style.bold = bold;
    elements.push(SlideElement::TextBox(TextBox {
        frame: rect,
        text: paragraphs.join("\n"),
        style,
    }));
}

fn parse_odf_len_mm(value: Option<&str>) -> Option<f32> {
    let value = value?;
    let trimmed = value.trim();
    if let Some(number) = trimmed.strip_suffix("cm") {
        return number.parse::<f32>().ok().map(|cm| cm * 10.0);
    }
    if let Some(number) = trimmed.strip_suffix("mm") {
        return number.parse::<f32>().ok();
    }
    if let Some(number) = trimmed.strip_suffix("in") {
        return number.parse::<f32>().ok().map(|inch| inch * 25.4);
    }
    if let Some(number) = trimmed.strip_suffix("pt") {
        return number.parse::<f32>().ok().map(|pt| pt * 25.4 / 72.0);
    }
    trimmed.parse::<f32>().ok()
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::{demo_presentation, to_pptx};

    #[test]
    fn pptx_round_trip_imports_slide_text() {
        let deck = demo_presentation("Demo");
        let bytes = to_pptx(&deck).expect("pptx");
        let loaded = from_pptx_bytes("Demo", &bytes).expect("import pptx");
        assert!(!loaded.slides.is_empty());
    }

    #[test]
    fn odp_round_trip_imports_slide_text() {
        let deck = demo_presentation("Demo");
        let bytes = lo_odf::save_presentation_document_bytes(&deck).expect("save odp");
        let loaded = from_odp_bytes("Demo", &bytes).expect("import odp");
        assert!(!loaded.slides.is_empty());
    }

    #[test]
    fn text_outline_creates_slides() {
        let deck = from_text_outline("Outline", "# First\n- one\n- two\n# Second\n- three\n");
        assert_eq!(deck.slides.len(), 2);
    }
}
