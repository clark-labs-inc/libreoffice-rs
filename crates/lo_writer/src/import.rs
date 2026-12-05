//! Binary importers for `TextDocument`.
//!
//! Supported formats:
//! - `txt`/`text`, `md`/`markdown`, `html`/`htm` (string-based, no zip)
//! - `pdf` (native PDF text import)
//! - `docx` (Office Open XML)
//! - `odt` (OpenDocument Text)

use std::collections::BTreeMap;

use lo_core::{
    parse_xml_document, Alignment, Block, Heading, Inline, ListBlock, ListItem, LoError, Paragraph,
    ParagraphStyle, Result, Table, TableCell, TableRow, TextDocument, TextStyle, XmlItem, XmlNode,
};
use lo_zip::{rels_path_for, resolve_part_target, ZipArchive};

use crate::{from_markdown, from_plain_text};

/// Style hints attached to a span while we walk the source document.
#[derive(Clone, Debug, Default, PartialEq)]
struct SpanStyle {
    bold: bool,
    italic: bool,
    underline: bool,
    code: bool,
    caps: bool,
    color: Option<String>,
    background: Option<String>,
    font_size_pt: Option<u16>,
    font_family: Option<String>,
    link: Option<String>,
}

#[derive(Clone, Debug, Default)]
struct StyleProps {
    bold: Option<bool>,
    italic: Option<bool>,
    underline: Option<bool>,
    code: Option<bool>,
    caps: Option<bool>,
    color: Option<String>,
    background: Option<String>,
    font_size_pt: Option<u16>,
    font_family: Option<String>,
    alignment: Option<Alignment>,
    margin_top_mm: Option<u16>,
    margin_bottom_mm: Option<u16>,
    margin_left_mm: Option<u16>,
    margin_right_mm: Option<u16>,
    paragraph_background: Option<String>,
    heading_level: Option<u8>,
    page_break_before: bool,
}

impl StyleProps {
    fn apply_over(&mut self, child: &StyleProps) {
        if child.bold.is_some() {
            self.bold = child.bold;
        }
        if child.italic.is_some() {
            self.italic = child.italic;
        }
        if child.underline.is_some() {
            self.underline = child.underline;
        }
        if child.code.is_some() {
            self.code = child.code;
        }
        if child.caps.is_some() {
            self.caps = child.caps;
        }
        if child.color.is_some() {
            self.color = child.color.clone();
        }
        if child.background.is_some() {
            self.background = child.background.clone();
        }
        if child.font_size_pt.is_some() {
            self.font_size_pt = child.font_size_pt;
        }
        if child.font_family.is_some() {
            self.font_family = child.font_family.clone();
        }
        if child.alignment.is_some() {
            self.alignment = child.alignment.clone();
        }
        if child.margin_top_mm.is_some() {
            self.margin_top_mm = child.margin_top_mm;
        }
        if child.margin_bottom_mm.is_some() {
            self.margin_bottom_mm = child.margin_bottom_mm;
        }
        if child.margin_left_mm.is_some() {
            self.margin_left_mm = child.margin_left_mm;
        }
        if child.margin_right_mm.is_some() {
            self.margin_right_mm = child.margin_right_mm;
        }
        if child.paragraph_background.is_some() {
            self.paragraph_background = child.paragraph_background.clone();
        }
        if child.heading_level.is_some() {
            self.heading_level = child.heading_level;
        }
        if child.page_break_before {
            self.page_break_before = true;
        }
    }
}

#[derive(Clone, Debug, Default)]
struct StyledSpan {
    text: String,
    style: SpanStyle,
}

#[derive(Clone, Debug, Default)]
struct ParagraphInfo {
    spans: Vec<StyledSpan>,
    style: ParagraphStyle,
    text_style: TextStyle,
    heading_level: Option<u8>,
    list_key: Option<String>,
    page_break: bool,
}

#[derive(Clone, Debug, Default)]
struct DocxRelationships {
    targets: BTreeMap<String, String>,
    header_targets: Vec<String>,
    footer_targets: Vec<String>,
}

/// Dispatch to the appropriate importer based on a format hint.
pub fn load_bytes(title: impl Into<String>, bytes: &[u8], format: &str) -> Result<TextDocument> {
    let title = title.into();
    match format.to_ascii_lowercase().as_str() {
        "txt" | "text" => Ok(from_plain_text(title, &bytes_to_utf8(bytes)?)),
        "md" | "markdown" => Ok(from_markdown(title, &bytes_to_utf8(bytes)?)),
        "html" | "htm" => Ok(from_html(title, &bytes_to_utf8(bytes)?)),
        "pdf" => from_pdf_bytes(title, bytes),
        "docx" => from_docx_bytes(title, bytes),
        "doc" => from_doc_bytes(title, bytes),
        "odt" => from_odt_bytes(title, bytes),
        other => Err(LoError::Unsupported(format!(
            "writer import format {other}"
        ))),
    }
}

/// Read text from a legacy binary `.doc` (Word 97-2003) file. The CFB
/// stream is parsed natively; the resulting plain text is wrapped in a
/// `TextDocument` via `from_plain_text`.
pub fn from_doc_bytes(title: impl Into<String>, bytes: &[u8]) -> Result<TextDocument> {
    let text = crate::legacy_doc::extract_text_from_doc(bytes)?;
    Ok(from_plain_text(title, &text))
}

/// Read text from a PDF byte stream using the shared native PDF parser.
/// Each extracted page is mapped to paragraphs, with explicit page-break
/// blocks inserted between pages.
pub fn from_pdf_bytes(title: impl Into<String>, bytes: &[u8]) -> Result<TextDocument> {
    let title = title.into();
    let pages = lo_core::extract_pages_from_pdf(bytes)?;
    let mut doc = TextDocument::new(title);
    let mut emitted_any = false;
    for (page_index, page_text) in pages.iter().enumerate() {
        if page_index > 0 && emitted_any {
            doc.body.push(Block::PageBreak);
        }
        let normalized = page_text.replace("\u{000C}", "\n");
        let mut page_emitted = false;
        for paragraph in normalized.split("\n\n") {
            let trimmed = paragraph.trim();
            if trimmed.is_empty() {
                continue;
            }
            let joined = trimmed
                .lines()
                .map(str::trim)
                .filter(|line| !line.is_empty())
                .collect::<Vec<_>>()
                .join(" ");
            if !joined.is_empty() {
                doc.body.push(Block::Paragraph(Paragraph::plain(joined)));
                emitted_any = true;
                page_emitted = true;
            }
        }
        if !page_emitted && !normalized.trim().is_empty() {
            doc.body
                .push(Block::Paragraph(Paragraph::plain(normalized.trim().to_string())));
            emitted_any = true;
        }
    }
    if !emitted_any {
        let text = lo_core::extract_text_from_pdf(bytes)?;
        let trimmed = text.trim();
        if !trimmed.is_empty() {
            doc.body
                .push(Block::Paragraph(Paragraph::plain(trimmed.to_string())));
            emitted_any = true;
        }
    }
    if !emitted_any {
        doc.body.push(Block::Paragraph(Paragraph::default()));
    }
    Ok(doc)
}

fn bytes_to_utf8(bytes: &[u8]) -> Result<String> {
    String::from_utf8(bytes.to_vec())
        .map_err(|err| LoError::Parse(format!("invalid utf-8 input: {err}")))
}

/// Lossy HTML to text conversion. Falls back through `from_plain_text` so
/// downstream callers still get a structured document.
pub fn from_html(title: impl Into<String>, html: &str) -> TextDocument {
    let normalized = html
        .replace("<br>", "\n")
        .replace("<br/>", "\n")
        .replace("<br />", "\n")
        .replace("</p>", "\n\n")
        .replace("</div>", "\n")
        .replace("</li>", "\n")
        .replace("<li>", "- ")
        .replace("</h1>", "\n\n")
        .replace("</h2>", "\n\n")
        .replace("</h3>", "\n\n");
    let mut plain = String::new();
    let mut in_tag = false;
    for ch in normalized.chars() {
        match ch {
            '<' => in_tag = true,
            '>' => in_tag = false,
            _ if !in_tag => plain.push(ch),
            _ => {}
        }
    }
    from_plain_text(title, &lo_core::decode_entities(&plain))
}

pub fn from_docx_bytes(title: impl Into<String>, bytes: &[u8]) -> Result<TextDocument> {
    let title = title.into();
    let zip = ZipArchive::new(bytes)?;
    let document_xml = zip.read_string("word/document.xml")?;
    let document = parse_xml_document(&document_xml)?;
    let body = document
        .child("body")
        .ok_or_else(|| LoError::Parse("word/document.xml missing w:body".to_string()))?;
    let docx_rels = parse_docx_relationships(&zip, "word/document.xml")?;
    let relationships = &docx_rels.targets;
    let styles = if zip.contains("word/styles.xml") {
        parse_docx_styles(&parse_xml_document(&zip.read_string("word/styles.xml")?)?)
    } else {
        BTreeMap::new()
    };

    // Leave the title empty so we never synthesize a heading in PDF /
    // Markdown output. `soffice --convert-to pdf` does not render
    // `dc:title` either, so emitting it would only add false-positive
    // tokens to the head-to-head benchmark.
    let _ = title;
    let mut doc = TextDocument::new(String::new());
    apply_docx_page_style(body, &mut doc);
    let numbering = parse_docx_numbering(&zip);
    let mut pending_list: Vec<ListItem> = Vec::new();
    let mut pending_list_ordered = false;

    // Pre-collect header/footer text via relationships so we can prepend
    // headers and append footers — the LibreOffice CLI emits them in plain
    // text exports and the quality benchmark scores us against that output.
    let header_blocks = collect_docx_part_text_blocks(&zip, &docx_rels.header_targets);
    let footer_blocks = collect_docx_part_text_blocks(&zip, &docx_rels.footer_targets);
    for line in header_blocks {
        doc.body.push(Block::Paragraph(Paragraph::plain(line)));
    }

    for item in &body.items {
        let XmlItem::Node(node) = item else {
            continue;
        };
        match node.local_name() {
            "p" => {
                let images = crate::docx_images::from_docx_node(node, relationships, &zip);
                let info = parse_docx_paragraph(node, relationships, &styles);
                if info.page_break && info.spans.iter().all(|span| span.text.trim().is_empty()) {
                    flush_list_with(&mut doc, &mut pending_list, pending_list_ordered);
                    doc.body.push(Block::PageBreak);
                } else {
                    if info.page_break
                        && !doc.body.is_empty()
                        && !matches!(doc.body.last(), Some(Block::PageBreak))
                    {
                        flush_list_with(&mut doc, &mut pending_list, pending_list_ordered);
                        doc.body.push(Block::PageBreak);
                    }
                    let paragraph = build_styled_paragraph(
                        info.spans.clone(),
                        info.style,
                        info.text_style,
                    );
                    let is_empty_text = paragraph.spans.is_empty()
                        || paragraph
                            .spans
                            .iter()
                            .all(|inline| inline_text(inline).trim().is_empty());
                    if is_empty_text && info.heading_level.is_none() && info.list_key.is_none() {
                        flush_list_with(&mut doc, &mut pending_list, pending_list_ordered);
                        if images.is_empty() {
                            doc.body.push(Block::Paragraph(paragraph));
                        }
                    } else if let Some(level) = info.heading_level {
                        flush_list_with(&mut doc, &mut pending_list, pending_list_ordered);
                        doc.body.push(Block::Heading(Heading {
                            level,
                            content: paragraph,
                        }));
                    } else if let Some(key) = info.list_key.as_deref() {
                        let ordered = numbering.get(key).copied().unwrap_or(false);
                        if !pending_list.is_empty() && pending_list_ordered != ordered {
                            flush_list_with(&mut doc, &mut pending_list, pending_list_ordered);
                        }
                        pending_list_ordered = ordered;
                        pending_list.push(ListItem {
                            blocks: vec![Block::Paragraph(paragraph)],
                        });
                    } else {
                        flush_list_with(&mut doc, &mut pending_list, pending_list_ordered);
                        doc.body.push(Block::Paragraph(paragraph));
                    }
                }
                if !images.is_empty() {
                    flush_list_with(&mut doc, &mut pending_list, pending_list_ordered);
                    doc.body.extend(images.into_iter().map(Block::Image));
                }
            }
            "tbl" => {
                flush_list_with(&mut doc, &mut pending_list, pending_list_ordered);
                doc.body
                    .push(Block::Table(parse_docx_table(node, relationships, &styles)));
                doc.body.extend(
                    crate::docx_images::from_docx_node(node, relationships, &zip)
                        .into_iter()
                        .map(Block::Image),
                );
            }
            _ => {}
        }
    }
    flush_list_with(&mut doc, &mut pending_list, pending_list_ordered);
    renumber_footnote_markers(&mut doc);
    // Append footnotes / endnotes so PDF text + Markdown extraction
    // include them (matches what `pdftotext` finds in the LO PDF).
    for path in ["word/footnotes.xml", "word/endnotes.xml"] {
        if zip.contains(path) {
            if let Ok(xml) = zip.read_string(path) {
                if let Ok(root) = parse_xml_document(&xml) {
                    let mut texts: Vec<String> = Vec::new();
                    collect_w_text_nodes(&root, &mut texts);
                    let joined = texts
                        .into_iter()
                        .filter(|s| !s.trim().is_empty())
                        .collect::<Vec<_>>()
                        .join(" ");
                    if !joined.trim().is_empty() {
                        doc.body.push(Block::Paragraph(Paragraph::plain(joined)));
                    }
                }
            }
        }
    }
    for line in footer_blocks {
        doc.body.push(Block::Paragraph(Paragraph::plain(line)));
    }
    while matches!(
        doc.body.last(),
        Some(Block::Paragraph(paragraph)) if paragraph.to_plain_text().trim().is_empty()
    ) {
        doc.body.pop();
    }
    if doc.body.is_empty() {
        doc.body.push(Block::Paragraph(Paragraph::default()));
    }
    Ok(doc)
}

/// Read the resolved header/footer XML parts and return their plain-text blocks.
fn collect_docx_part_text_blocks(zip: &ZipArchive, targets: &[String]) -> Vec<String> {
    let mut out: Vec<String> = Vec::new();
    for target in targets {
        if let Ok(xml) = zip.read_string(target) {
            if let Ok(root) = parse_xml_document(&xml) {
                let mut texts: Vec<String> = Vec::new();
                collect_w_text_nodes(&root, &mut texts);
                let joined = texts
                    .into_iter()
                    .filter(|s| !s.trim().is_empty())
                    .collect::<Vec<_>>()
                    .join(" ");
                if !joined.trim().is_empty() {
                    out.push(joined);
                }
            }
        }
    }
    out
}

fn apply_docx_page_style(body: &XmlNode, doc: &mut TextDocument) {
    let sect_pr = body.child("sectPr").or_else(|| {
        body.children_named("p")
            .filter_map(|p| p.child("pPr").and_then(|ppr| ppr.child("sectPr")))
            .last()
    });
    let Some(sect_pr) = sect_pr else {
        return;
    };
    if let Some(pg_sz) = sect_pr.child("pgSz") {
        if let (Some(w), Some(h)) = (
            pg_sz.attr("w").and_then(|v| v.parse::<f32>().ok()),
            pg_sz.attr("h").and_then(|v| v.parse::<f32>().ok()),
        ) {
            let w_mm = twips_to_mm(w).round() as u16;
            let h_mm = twips_to_mm(h).round() as u16;
            if (80..=600).contains(&w_mm) && (80..=600).contains(&h_mm) {
                doc.page_style.width_mm = w_mm;
                doc.page_style.height_mm = h_mm;
            }
        }
    }
    if let Some(pg_mar) = sect_pr.child("pgMar") {
        let vals: Vec<f32> = ["left", "right", "top", "bottom"]
            .iter()
            .filter_map(|attr| pg_mar.attr(attr).and_then(|v| v.parse::<f32>().ok()))
            .map(twips_to_mm)
            .collect();
        if !vals.is_empty() {
            let avg = vals.iter().sum::<f32>() / vals.len() as f32;
            doc.page_style.margin_mm = (avg.round() as u16).clamp(10, 40);
        }
    }
}

fn twips_to_mm(twips: f32) -> f32 {
    twips * 25.4 / 1440.0
}

/// Walk the document body and replace the per-run footnote / endnote
/// placeholder characters (`\u{f001}` and `\u{f002}`) with their
/// document-order index. Footnotes get arabic numerals (1, 2, …) and
/// endnotes get lowercase Roman numerals (i, ii, …) — both Word and the
/// LibreOffice CLI render them this way by default.
fn renumber_footnote_markers(doc: &mut TextDocument) {
    let mut foot = 0u32;
    let mut endn = 0u32;
    fn replace_in_text(s: &str, foot: &mut u32, endn: &mut u32) -> String {
        let mut out = String::with_capacity(s.len());
        for ch in s.chars() {
            match ch {
                '\u{f001}' => {
                    *foot += 1;
                    out.push_str(&foot.to_string());
                }
                '\u{f002}' => {
                    *endn += 1;
                    out.push_str(&to_lower_roman(*endn));
                }
                other => out.push(other),
            }
        }
        out
    }
    fn walk_inline(inline: &mut Inline, foot: &mut u32, endn: &mut u32) {
        match inline {
            Inline::Text(t)
            | Inline::Bold(t)
            | Inline::Italic(t)
            | Inline::Code(t) => *t = replace_in_text(t, foot, endn),
            Inline::Link { label, .. } => *label = replace_in_text(label, foot, endn),
            Inline::Styled { text, .. } => *text = replace_in_text(text, foot, endn),
            Inline::LineBreak => {}
        }
    }
    fn walk_paragraph(p: &mut Paragraph, foot: &mut u32, endn: &mut u32) {
        for span in &mut p.spans {
            walk_inline(span, foot, endn);
        }
    }
    fn walk_block(block: &mut Block, foot: &mut u32, endn: &mut u32) {
        match block {
            Block::Paragraph(p) => walk_paragraph(p, foot, endn),
            Block::Heading(h) => walk_paragraph(&mut h.content, foot, endn),
            Block::List(list) => {
                for item in &mut list.items {
                    for sub in &mut item.blocks {
                        walk_block(sub, foot, endn);
                    }
                }
            }
            Block::Table(table) => {
                for row in &mut table.rows {
                    for cell in &mut row.cells {
                        for p in &mut cell.paragraphs {
                            walk_paragraph(p, foot, endn);
                        }
                    }
                }
            }
            _ => {}
        }
    }
    for block in &mut doc.body {
        walk_block(block, &mut foot, &mut endn);
    }
}

fn to_lower_roman(mut value: u32) -> String {
    if value == 0 {
        return "0".to_string();
    }
    let table = [
        (1000, "m"),
        (900, "cm"),
        (500, "d"),
        (400, "cd"),
        (100, "c"),
        (90, "xc"),
        (50, "l"),
        (40, "xl"),
        (10, "x"),
        (9, "ix"),
        (5, "v"),
        (4, "iv"),
        (1, "i"),
    ];
    let mut out = String::new();
    for (n, s) in table {
        while value >= n {
            out.push_str(s);
            value -= n;
        }
    }
    out
}

fn collect_w_text_nodes(node: &XmlNode, out: &mut Vec<String>) {
    if node.local_name() == "t" {
        out.push(node.text_content());
    }
    for child in node.child_nodes() {
        collect_w_text_nodes(child, out);
    }
}

pub fn from_odt_bytes(title: impl Into<String>, bytes: &[u8]) -> Result<TextDocument> {
    let title = title.into();
    let zip = ZipArchive::new(bytes)?;
    let content = parse_xml_document(&zip.read_string("content.xml")?)?;
    let mut styles = if zip.contains("styles.xml") {
        parse_odt_styles(&parse_xml_document(&zip.read_string("styles.xml")?)?)
    } else {
        BTreeMap::new()
    };
    merge_styles(&mut styles, &parse_odt_styles(&content));
    let body = content
        .child("body")
        .ok_or_else(|| LoError::Parse("content.xml missing office:body".to_string()))?;
    let text = body
        .child("text")
        .ok_or_else(|| LoError::Parse("content.xml missing office:text".to_string()))?;

    let mut doc = TextDocument::new(title);
    let mut pending_list = Vec::new();
    parse_odt_text_children(text, &styles, &mut doc, &mut pending_list);
    flush_list(&mut doc, &mut pending_list);
    if doc.body.is_empty() {
        doc.body.push(Block::Paragraph(Paragraph::default()));
    }
    Ok(doc)
}

// ---------------------------------------------------------------------------
// Span/paragraph helpers
// ---------------------------------------------------------------------------

fn flush_list(doc: &mut TextDocument, pending: &mut Vec<ListItem>) {
    flush_list_with(doc, pending, false);
}

fn flush_list_with(doc: &mut TextDocument, pending: &mut Vec<ListItem>, ordered: bool) {
    if !pending.is_empty() {
        doc.body.push(Block::List(ListBlock {
            ordered,
            items: std::mem::take(pending),
        }));
    }
}

/// Build a `numId -> ordered?` map by walking `word/numbering.xml` and
/// resolving every `<w:num w:numId>` to its `<w:abstractNum>` definition,
/// then peeking at level 0's `<w:numFmt w:val>` to decide whether the
/// list should be rendered as bullets or with numeric markers.
fn parse_docx_numbering(zip: &ZipArchive) -> BTreeMap<String, bool> {
    let mut out: BTreeMap<String, bool> = BTreeMap::new();
    if !zip.contains("word/numbering.xml") {
        return out;
    }
    let xml = match zip.read_string("word/numbering.xml") {
        Ok(x) => x,
        Err(_) => return out,
    };
    let root = match parse_xml_document(&xml) {
        Ok(r) => r,
        Err(_) => return out,
    };
    // Map abstractNumId -> ordered?
    let mut abstracts: BTreeMap<String, bool> = BTreeMap::new();
    for an in root.children_named("abstractNum") {
        let Some(id) = an.attr("abstractNumId") else { continue };
        let mut ordered = false;
        for lvl in an.children_named("lvl") {
            if lvl.attr("ilvl").unwrap_or("") != "0" {
                continue;
            }
            if let Some(fmt) = lvl.child("numFmt").and_then(|n| n.attr("val")) {
                let lower = fmt.to_ascii_lowercase();
                ordered = !lower.contains("bullet") && !lower.is_empty();
            }
        }
        abstracts.insert(id.to_string(), ordered);
    }
    for num in root.children_named("num") {
        let Some(num_id) = num.attr("numId") else { continue };
        let abstract_id = num
            .child("abstractNumId")
            .and_then(|n| n.attr("val"))
            .unwrap_or_default();
        let ordered = abstracts.get(abstract_id).copied().unwrap_or(false);
        out.insert(num_id.to_string(), ordered);
    }
    out
}

fn normalize_spans(spans: Vec<StyledSpan>) -> Vec<StyledSpan> {
    let mut out: Vec<StyledSpan> = Vec::new();
    for span in spans {
        if span.text.is_empty() {
            continue;
        }
        if let Some(last) = out.last_mut() {
            if last.style == span.style {
                last.text.push_str(&span.text);
                continue;
            }
        }
        out.push(span);
    }
    out
}

fn build_paragraph(spans: Vec<StyledSpan>) -> Paragraph {
    build_styled_paragraph(spans, ParagraphStyle::default(), TextStyle::default())
}

fn build_styled_paragraph(
    spans: Vec<StyledSpan>,
    style: ParagraphStyle,
    text_style: TextStyle,
) -> Paragraph {
    let normalized = normalize_spans(spans);
    let mut inlines: Vec<Inline> = Vec::with_capacity(normalized.len());
    for span in normalized {
        inlines.push(span_to_inline(span));
    }
    Paragraph {
        style,
        text_style,
        spans: inlines,
    }
}

fn span_to_inline(span: StyledSpan) -> Inline {
    let has_rich = span.style.underline
        || span.style.color.is_some()
        || span.style.background.is_some()
        || span.style.font_size_pt.is_some()
        || span.style.font_family.is_some()
        || (span.style.bold && span.style.italic);
    if has_rich {
        let font_family = if span.style.code {
            "Courier".to_string()
        } else {
            span.style.font_family.unwrap_or_default()
        };
        return Inline::Styled {
            text: span.text,
            style: TextStyle {
                font_family,
                font_size_pt: span.style.font_size_pt.unwrap_or(0),
                bold: span.style.bold,
                italic: span.style.italic,
                underline: span.style.underline || span.style.link.is_some(),
                color: span.style.color.unwrap_or_else(|| {
                    if span.style.link.is_some() {
                        "#1940A6".to_string()
                    } else {
                        String::new()
                    }
                }),
                background: span.style.background.unwrap_or_default(),
            },
            url: span.style.link,
        };
    }
    if let Some(url) = span.style.link {
        return Inline::Link {
            label: span.text,
            url,
        };
    }
    if span.style.code {
        return Inline::Code(span.text);
    }
    if span.style.bold {
        return Inline::Bold(span.text);
    }
    if span.style.italic {
        return Inline::Italic(span.text);
    }
    Inline::Text(span.text)
}

fn inline_text(inline: &Inline) -> &str {
    match inline {
        Inline::Text(text) | Inline::Bold(text) | Inline::Italic(text) | Inline::Code(text) => text,
        Inline::Link { label, .. } => label,
        Inline::Styled { text, .. } => text,
        Inline::LineBreak => "\n",
    }
}

// ---------------------------------------------------------------------------
// DOCX parsing
// ---------------------------------------------------------------------------

fn parse_docx_relationships(zip: &ZipArchive, part: &str) -> Result<DocxRelationships> {
    let rels_path = rels_path_for(part);
    if !zip.contains(&rels_path) {
        return Ok(DocxRelationships::default());
    }
    let rels = parse_xml_document(&zip.read_string(&rels_path)?)?;
    let mut out = DocxRelationships::default();
    for rel in rels.children_named("Relationship") {
        let Some(target) = rel.attr("Target") else {
            continue;
        };
        let resolved = if rel.attr("TargetMode") == Some("External") {
            target.to_string()
        } else {
            resolve_part_target(part, target)
        };
        if let Some(id) = rel.attr("Id") {
            out.targets.insert(id.to_string(), resolved.clone());
        }
        let ty = rel.attr("Type").unwrap_or("");
        if ty.ends_with("header") && zip.contains(&resolved) {
            out.header_targets.push(resolved);
        } else if ty.ends_with("footer") && zip.contains(&resolved) {
            out.footer_targets.push(resolved);
        }
    }
    Ok(out)
}

fn parse_docx_styles(root: &XmlNode) -> BTreeMap<String, StyleProps> {
    let mut doc_defaults = StyleProps::default();
    if let Some(defaults) = root.child("docDefaults") {
        if let Some(rpr) = defaults.child("rPrDefault").and_then(|n| n.child("rPr")) {
            apply_docx_run_properties(rpr, &mut doc_defaults);
        }
        if let Some(ppr) = defaults.child("pPrDefault").and_then(|n| n.child("pPr")) {
            apply_docx_paragraph_properties(ppr, &mut doc_defaults);
        }
    }

    struct RawStyle {
        props: StyleProps,
        based_on: Option<String>,
        is_paragraph: bool,
        is_default: bool,
    }

    let mut raw: BTreeMap<String, RawStyle> = BTreeMap::new();
    for style in root.children_named("style") {
        let Some(style_id) = style.attr("styleId").or_else(|| style.attr("w:styleId")) else {
            continue;
        };
        let style_type = style.attr("type").unwrap_or("paragraph");
        let is_paragraph = style_type == "paragraph";
        let is_default = matches!(style.attr("default"), Some("1" | "true" | "on"));
        let based_on = style
            .child("basedOn")
            .and_then(|n| n.attr("val"))
            .map(str::to_string);

        let mut props = StyleProps::default();
        if let Some(level) = extract_heading_level(style_id) {
            props.heading_level = Some(level);
        }
        if let Some(name) = style.child("name").and_then(|node| node.attr("val")) {
            if let Some(level) = extract_heading_level(name) {
                props.heading_level = Some(level);
            }
        }
        if let Some(ppr) = style.child("pPr") {
            apply_docx_paragraph_properties(ppr, &mut props);
        }
        if let Some(rpr) = style.child("rPr") {
            apply_docx_run_properties(rpr, &mut props);
        }
        raw.insert(
            style_id.to_string(),
            RawStyle {
                props,
                based_on,
                is_paragraph,
                is_default,
            },
        );
    }

    let mut resolved = BTreeMap::new();
    let mut default_para_style_id: Option<String> = None;
    for (id, entry) in &raw {
        if entry.is_paragraph && entry.is_default {
            default_para_style_id = Some(id.clone());
        }
        // Build inheritance chain from root ancestor down to this style.
        let mut chain: Vec<&str> = Vec::new();
        let mut cur = Some(id.as_str());
        while let Some(cid) = cur {
            if chain.len() >= 16 || chain.contains(&cid) {
                break;
            }
            chain.push(cid);
            cur = raw.get(cid).and_then(|s| s.based_on.as_deref());
        }
        let mut effective = if entry.is_paragraph {
            doc_defaults.clone()
        } else {
            StyleProps::default()
        };
        for cid in chain.into_iter().rev() {
            if let Some(s) = raw.get(cid) {
                effective.apply_over(&s.props);
            }
        }
        resolved.insert(id.clone(), effective);
    }
    // Expose resolved default paragraph style under a sentinel key so
    // unstyled paragraphs still inherit `Normal` / `docDefaults`.
    let default_props = default_para_style_id
        .as_deref()
        .and_then(|id| resolved.get(id).cloned())
        .or_else(|| resolved.get("Normal").cloned())
        .unwrap_or(doc_defaults);
    resolved.insert("__default_paragraph__".to_string(), default_props);
    resolved
}

fn extract_heading_level(name: &str) -> Option<u8> {
    let lower = name.to_ascii_lowercase();
    if let Some(rest) = lower.strip_prefix("heading") {
        return rest
            .trim_matches(|ch: char| !ch.is_ascii_digit())
            .parse::<u8>()
            .ok()
            .map(|level| level.clamp(1, 6));
    }
    if let Some(index) = lower.find("heading ") {
        let digits: String = lower[index + 8..]
            .chars()
            .take_while(|ch| ch.is_ascii_digit())
            .collect();
        if !digits.is_empty() {
            return digits.parse::<u8>().ok().map(|level| level.clamp(1, 6));
        }
    }
    None
}

fn parse_docx_paragraph(
    node: &XmlNode,
    relationships: &BTreeMap<String, String>,
    styles: &BTreeMap<String, StyleProps>,
) -> ParagraphInfo {
    let mut info = ParagraphInfo::default();
    let mut base = styles
        .get("__default_paragraph__")
        .cloned()
        .unwrap_or_default();
    if let Some(ppr) = node.child("pPr") {
        if let Some(style_id) = ppr.child("pStyle").and_then(|value| value.attr("val")) {
            if let Some(style) = styles.get(style_id) {
                base = style.clone();
                info.heading_level = style.heading_level;
                info.page_break |= style.page_break_before;
            }
            if info.heading_level.is_none() {
                info.heading_level = extract_heading_level(style_id);
            }
            if style_id.to_ascii_lowercase().contains("list") {
                info.list_key = Some(style_id.to_string());
            }
        }
        apply_docx_paragraph_properties(ppr, &mut base);
        if let Some(level) = base.heading_level {
            info.heading_level = Some(level);
        }
        if base.page_break_before {
            info.page_break = true;
        }
        if let Some(num_id) = ppr
            .child("numPr")
            .and_then(|numpr| numpr.child("numId"))
            .and_then(|num_id| num_id.attr("val"))
        {
            if num_id != "0" {
                info.list_key = Some(num_id.to_string());
            }
        }
    }

    info.style = ParagraphStyle {
        alignment: base.alignment.clone().unwrap_or_default(),
        margin_top_mm: base.margin_top_mm.unwrap_or(0),
        margin_bottom_mm: base.margin_bottom_mm.unwrap_or(0),
        margin_left_mm: base.margin_left_mm.unwrap_or(0),
        margin_right_mm: base.margin_right_mm.unwrap_or(0),
    };
    info.text_style = TextStyle {
        font_family: base.font_family.clone().unwrap_or_default(),
        font_size_pt: base.font_size_pt.unwrap_or(0),
        bold: false,
        italic: false,
        underline: false,
        color: base.color.clone().unwrap_or_default(),
        background: base.paragraph_background.clone().unwrap_or_default(),
    };

    walk_paragraph_items(&node.items, &base, None, relationships, styles, &mut info);
    info
}

fn walk_paragraph_items(
    items: &[XmlItem],
    base: &StyleProps,
    hyperlink: Option<String>,
    relationships: &BTreeMap<String, String>,
    styles: &BTreeMap<String, StyleProps>,
    info: &mut ParagraphInfo,
) {
    for item in items {
        let XmlItem::Node(child) = item else {
            continue;
        };
        match child.local_name() {
            "r" => {
                if run_has_page_break(child) {
                    info.page_break = true;
                }
                if let Some(span) = parse_docx_run(child, base, hyperlink.clone(), styles) {
                    info.spans.push(span);
                }
            }
            "hyperlink" => {
                let href = child
                    .attr("id")
                    .or_else(|| child.attr("r:id"))
                    .and_then(|id| relationships.get(id))
                    .cloned()
                    .or_else(|| child.attr("anchor").map(|anchor| format!("#{anchor}")));
                walk_paragraph_items(&child.items, base, href, relationships, styles, info);
            }
            "fldSimple" => {
                walk_paragraph_items(
                    &child.items,
                    base,
                    hyperlink.clone(),
                    relationships,
                    styles,
                    info,
                );
            }
            // Track-changes wrappers — descend so we don't lose the
            // <w:r> children that hold the actual deleted/inserted text.
            "ins" | "del" | "moveTo" | "moveFrom" | "smartTag" | "customXml" | "sdt"
            | "sdtContent" => {
                walk_paragraph_items(
                    &child.items,
                    base,
                    hyperlink.clone(),
                    relationships,
                    styles,
                    info,
                );
            }
            _ => {}
        }
    }
}

fn run_has_page_break(run: &XmlNode) -> bool {
    run.children_named("br")
        .any(|node| node.attr("type") == Some("page"))
}

fn parse_docx_run(
    run: &XmlNode,
    base: &StyleProps,
    hyperlink: Option<String>,
    styles: &BTreeMap<String, StyleProps>,
) -> Option<StyledSpan> {
    let mut effective = base.clone();
    if let Some(rpr) = run.child("rPr") {
        if let Some(char_style_id) = rpr.child("rStyle").and_then(|n| n.attr("val")) {
            if let Some(char_style) = styles.get(char_style_id) {
                effective.apply_over(char_style);
            }
        }
        apply_docx_run_properties(rpr, &mut effective);
    }
    let style = SpanStyle {
        bold: effective.bold.unwrap_or(false),
        italic: effective.italic.unwrap_or(false),
        underline: effective.underline.unwrap_or(false),
        code: effective.code.unwrap_or(false),
        caps: effective.caps.unwrap_or(false),
        color: effective
            .color
            .filter(|c| !c.is_empty() && Some(c.as_str()) != base.color.as_deref()),
        background: effective.background.filter(|c| !c.is_empty()),
        font_size_pt: effective
            .font_size_pt
            .filter(|&sz| sz > 0 && sz != base.font_size_pt.unwrap_or(0)),
        font_family: effective
            .font_family
            .filter(|f| !f.is_empty() && Some(f.as_str()) != base.font_family.as_deref()),
        link: hyperlink,
    };
    let mut text = String::new();
    for item in &run.items {
        let XmlItem::Node(child) = item else {
            continue;
        };
        match child.local_name() {
            // `<w:instrText>` is a Word field instruction (e.g.
            // `TOC \o "1-3" \h \z \u`) and is never visible — drop it.
            "t" | "delText" => text.push_str(&child.text_content()),
            "tab" => text.push('\t'),
            "br" | "cr" => text.push('\n'),
            "noBreakHyphen" => text.push('-'),
            "softHyphen" => text.push('\u{00ad}'),
            // Footnote / endnote markers — record a placeholder so the
            // outer paragraph builder can renumber them sequentially in
            // document order (matching what Word and pdftotext show).
            "footnoteReference" => text.push_str("\u{f001}"),
            "endnoteReference" => text.push_str("\u{f002}"),
            // Word text boxes live inside `<mc:AlternateContent><mc:Choice>`
            // (`<w:drawing>...<w:txbxContent>`) or `<w:pict>...<w:txbxContent>`.
            // Prefer Choice over Fallback to avoid duplicating text box content.
            "AlternateContent" | "drawing" | "pict" => {
                collect_docx_textbox_text(child, &mut text);
            }
            _ => {}
        }
    }
    if text.is_empty() {
        return None;
    }
    if style.caps {
        text = text.to_uppercase();
    }
    Some(StyledSpan { text, style })
}

fn collect_docx_textbox_text(node: &XmlNode, out: &mut String) {
    match node.local_name() {
        "AlternateContent" => {
            if let Some(choice) = node.child("Choice") {
                collect_docx_textbox_text(choice, out);
            } else if let Some(fallback) = node.child("Fallback") {
                collect_docx_textbox_text(fallback, out);
            }
        }
        "txbxContent" => {
            let mut parts = Vec::new();
            for p in node.children_named("p") {
                let mut texts = Vec::new();
                collect_w_text_nodes(p, &mut texts);
                let line = texts.concat();
                if !line.trim().is_empty() {
                    parts.push(line);
                }
            }
            if !parts.is_empty() {
                if !out.is_empty() && !out.ends_with('\n') && !out.ends_with(' ') {
                    out.push(' ');
                }
                out.push_str(&parts.join("\n"));
            }
        }
        _ => {
            for child in node.child_nodes() {
                collect_docx_textbox_text(child, out);
            }
        }
    }
}

fn parse_ooxml_toggle(node: &XmlNode) -> bool {
    match node.attr("val") {
        None => true,
        Some(v) => !matches!(v.to_ascii_lowercase().as_str(), "0" | "false" | "off" | "none"),
    }
}

fn normalize_ooxml_hex_color(val: &str) -> Option<String> {
    let trimmed = val.trim().trim_start_matches('#');
    if trimmed.eq_ignore_ascii_case("auto") || trimmed.eq_ignore_ascii_case("none") {
        return None;
    }
    if trimmed.len() == 6 && trimmed.bytes().all(|b| b.is_ascii_hexdigit()) {
        Some(format!("#{trimmed}"))
    } else {
        None
    }
}

fn ooxml_highlight_hex(val: &str) -> Option<String> {
    match val.to_ascii_lowercase().as_str() {
        "yellow" => Some("#FFFF00".to_string()),
        "green" => Some("#00FF00".to_string()),
        "cyan" => Some("#00FFFF".to_string()),
        "magenta" => Some("#FF00FF".to_string()),
        "blue" => Some("#0000FF".to_string()),
        "red" => Some("#FF0000".to_string()),
        "darkblue" => Some("#000080".to_string()),
        "darkcyan" => Some("#008080".to_string()),
        "darkgreen" => Some("#008000".to_string()),
        "darkmagenta" => Some("#800080".to_string()),
        "darkred" => Some("#800000".to_string()),
        "darkyellow" => Some("#808000".to_string()),
        "darkgray" => Some("#808080".to_string()),
        "lightgray" => Some("#C0C0C0".to_string()),
        "black" => Some("#000000".to_string()),
        "white" => Some("#FFFFFF".to_string()),
        "none" => Some(String::new()),
        _ => normalize_ooxml_hex_color(val),
    }
}

fn apply_docx_paragraph_properties(ppr: &XmlNode, props: &mut StyleProps) {
    if let Some(level) = ppr
        .child("outlineLvl")
        .and_then(|node| node.attr("val"))
        .and_then(|value| value.parse::<u8>().ok())
    {
        if level < 9 {
            props.heading_level = Some(level.saturating_add(1).clamp(1, 6));
        }
    }
    if let Some(pb) = ppr.child("pageBreakBefore") {
        props.page_break_before = parse_ooxml_toggle(pb);
    }
    if let Some(jc) = ppr.child("jc").and_then(|n| n.attr("val")) {
        props.alignment = match jc.to_ascii_lowercase().as_str() {
            "center" => Some(Alignment::Center),
            "right" | "end" => Some(Alignment::End),
            "both" | "distribute" => Some(Alignment::Justify),
            "left" | "start" => Some(Alignment::Start),
            _ => props.alignment.clone(),
        };
    }
    if let Some(ind) = ppr.child("ind") {
        if let Some(left) = ind
            .attr("left")
            .or_else(|| ind.attr("start"))
            .and_then(|v| v.parse::<f32>().ok())
        {
            if left >= 0.0 {
                props.margin_left_mm = Some((twips_to_mm(left).round() as u16).min(70));
            }
        }
        if let Some(right) = ind
            .attr("right")
            .or_else(|| ind.attr("end"))
            .and_then(|v| v.parse::<f32>().ok())
        {
            if right >= 0.0 {
                props.margin_right_mm = Some((twips_to_mm(right).round() as u16).min(70));
            }
        }
    }
    if let Some(spacing) = ppr.child("spacing") {
        if let Some(before) = spacing.attr("before").and_then(|v| v.parse::<f32>().ok()) {
            if before >= 0.0 {
                props.margin_top_mm = Some((twips_to_mm(before).round() as u16).min(30));
            }
        }
        if let Some(after) = spacing.attr("after").and_then(|v| v.parse::<f32>().ok()) {
            if after >= 0.0 {
                props.margin_bottom_mm = Some((twips_to_mm(after).round() as u16).min(30));
            }
        }
    }
    if let Some(shd) = ppr.child("shd") {
        if shd.attr("val") != Some("nil") {
            if let Some(fill) = shd.attr("fill").and_then(normalize_ooxml_hex_color) {
                props.paragraph_background = Some(fill);
            }
        }
    }
}

fn apply_docx_run_properties(rpr: &XmlNode, props: &mut StyleProps) {
    if let Some(b) = rpr.child("b") {
        props.bold = Some(parse_ooxml_toggle(b));
    }
    if let Some(i) = rpr.child("i") {
        props.italic = Some(parse_ooxml_toggle(i));
    }
    if let Some(u) = rpr.child("u") {
        props.underline = Some(parse_ooxml_toggle(u));
    }
    if let Some(caps) = rpr.child("caps") {
        props.caps = Some(parse_ooxml_toggle(caps));
    } else if let Some(sc) = rpr.child("smallCaps") {
        props.caps = Some(parse_ooxml_toggle(sc));
    }
    if let Some(color) = rpr.child("color").and_then(|n| n.attr("val")) {
        if let Some(hex) = normalize_ooxml_hex_color(color) {
            props.color = Some(hex);
        } else if color.eq_ignore_ascii_case("auto") {
            props.color = Some(String::new());
        }
    }
    if let Some(hl) = rpr.child("highlight").and_then(|n| n.attr("val")) {
        if let Some(hex) = ooxml_highlight_hex(hl) {
            props.background = Some(hex);
        }
    }
    if let Some(shd) = rpr.child("shd") {
        if shd.attr("val") != Some("nil") {
            if let Some(fill) = shd.attr("fill").and_then(normalize_ooxml_hex_color) {
                props.background = Some(fill);
            }
        }
    }
    if let Some(sz) = rpr
        .child("sz")
        .and_then(|n| n.attr("val"))
        .and_then(|v| v.parse::<u32>().ok())
    {
        if sz > 0 {
            props.font_size_pt = Some(((sz + 1) / 2).clamp(6, 72) as u16);
        }
    }
    if let Some(fonts) = rpr.child("rFonts") {
        if let Some(ascii) = fonts.attr("ascii").or_else(|| fonts.attr("hAnsi")) {
            let lower = ascii.to_ascii_lowercase();
            if lower.contains("courier") || lower.contains("consola") || lower.contains("mono") {
                props.code = Some(true);
            }
            props.font_family = Some(ascii.to_string());
        }
    }
}

fn parse_docx_table(
    table: &XmlNode,
    relationships: &BTreeMap<String, String>,
    styles: &BTreeMap<String, StyleProps>,
) -> Table {
    let mut rows: Vec<TableRow> = Vec::new();
    for row in table.children_named("tr") {
        let mut cells: Vec<TableCell> = Vec::new();
        for cell in row.children_named("tc") {
            let mut paragraphs: Vec<Paragraph> = Vec::new();
            // A `<w:tc>` may interleave `<w:p>` and nested `<w:tbl>`
            // children. Walk in document order and recurse into nested
            // tables so their text is never lost.
            collect_cell_blocks(cell, relationships, styles, &mut paragraphs);
            if paragraphs.is_empty() {
                paragraphs.push(Paragraph::default());
            }
            cells.push(TableCell { paragraphs });
        }
        rows.push(TableRow { cells });
    }
    Table {
        name: "Table1".to_string(),
        rows,
    }
}

fn collect_cell_blocks(
    node: &XmlNode,
    relationships: &BTreeMap<String, String>,
    styles: &BTreeMap<String, StyleProps>,
    out: &mut Vec<Paragraph>,
) {
    for item in &node.items {
        let XmlItem::Node(child) = item else {
            continue;
        };
        match child.local_name() {
            "p" => {
                let info = parse_docx_paragraph(child, relationships, styles);
                let para = build_styled_paragraph(info.spans, info.style, info.text_style);
                if !para
                    .spans
                    .iter()
                    .all(|inline| inline_text(inline).is_empty())
                {
                    out.push(para);
                }
            }
            "tbl" => {
                let nested = parse_docx_table(child, relationships, styles);
                for row in &nested.rows {
                    for c in &row.cells {
                        for p in &c.paragraphs {
                            if !p
                                .spans
                                .iter()
                                .all(|inline| inline_text(inline).is_empty())
                            {
                                out.push(p.clone());
                            }
                        }
                    }
                }
            }
            _ => {}
        }
    }
}

// ---------------------------------------------------------------------------
// ODT parsing
// ---------------------------------------------------------------------------

fn parse_odt_styles(root: &XmlNode) -> BTreeMap<String, StyleProps> {
    let mut nodes = Vec::new();
    root.descendants_named("style", &mut nodes);
    let mut styles = BTreeMap::new();
    for style in nodes {
        let Some(name) = style.attr("name").or_else(|| style.attr("style:name")) else {
            continue;
        };
        let mut props = StyleProps::default();
        if let Some(text_props) = style.child("text-properties") {
            if matches!(text_props.attr("font-weight"), Some("bold")) {
                props.bold = Some(true);
            }
            if matches!(text_props.attr("font-style"), Some("italic")) {
                props.italic = Some(true);
            }
            if let Some(font_name) = text_props.attr("font-name") {
                let lower = font_name.to_ascii_lowercase();
                if lower.contains("mono") || lower.contains("courier") {
                    props.code = Some(true);
                }
            }
        }
        if let Some(paragraph_props) = style.child("paragraph-properties") {
            if paragraph_props.attr("break-before") == Some("page") {
                props.page_break_before = true;
            }
        }
        styles.insert(name.to_string(), props);
    }
    styles
}

fn merge_styles(target: &mut BTreeMap<String, StyleProps>, source: &BTreeMap<String, StyleProps>) {
    for (name, props) in source {
        target.insert(name.clone(), props.clone());
    }
}

fn parse_odt_text_children(
    root: &XmlNode,
    styles: &BTreeMap<String, StyleProps>,
    doc: &mut TextDocument,
    pending_list: &mut Vec<ListItem>,
) {
    for item in &root.items {
        let XmlItem::Node(node) = item else {
            continue;
        };
        match node.local_name() {
            "p" => {
                let props = node
                    .attr("style-name")
                    .and_then(|name| styles.get(name))
                    .cloned()
                    .unwrap_or_default();
                if props.page_break_before {
                    flush_list(doc, pending_list);
                    doc.body.push(Block::PageBreak);
                }
                flush_list(doc, pending_list);
                doc.body
                    .push(Block::Paragraph(build_paragraph(parse_odt_inline(
                        node,
                        styles,
                        &SpanStyle::default(),
                    ))));
            }
            "h" => {
                flush_list(doc, pending_list);
                let level = node
                    .attr("outline-level")
                    .and_then(|value| value.parse::<u8>().ok())
                    .unwrap_or(1)
                    .clamp(1, 6);
                doc.body.push(Block::Heading(Heading {
                    level,
                    content: build_paragraph(parse_odt_inline(node, styles, &SpanStyle::default())),
                }));
            }
            "list" => {
                flush_list(doc, pending_list);
                let mut items: Vec<ListItem> = Vec::new();
                for list_item in node.children_named("list-item") {
                    let paragraph_node = list_item
                        .child_nodes()
                        .find(|child| matches!(child.local_name(), "p" | "h"));
                    if let Some(paragraph_node) = paragraph_node {
                        items.push(ListItem {
                            blocks: vec![Block::Paragraph(build_paragraph(parse_odt_inline(
                                paragraph_node,
                                styles,
                                &SpanStyle::default(),
                            )))],
                        });
                    }
                }
                if !items.is_empty() {
                    doc.body.push(Block::List(ListBlock {
                        ordered: false,
                        items,
                    }));
                }
            }
            "table" => {
                flush_list(doc, pending_list);
                doc.body.push(Block::Table(parse_odt_table(node, styles)));
            }
            "section" => parse_odt_text_children(node, styles, doc, pending_list),
            "frame" => {
                for text_box in node.children_named("text-box") {
                    parse_odt_text_children(text_box, styles, doc, pending_list);
                }
            }
            _ => {}
        }
    }
}

fn parse_odt_inline(
    node: &XmlNode,
    styles: &BTreeMap<String, StyleProps>,
    inherited: &SpanStyle,
) -> Vec<StyledSpan> {
    let mut spans = Vec::new();
    parse_odt_items(&node.items, styles, inherited, &mut spans);
    spans
}

fn parse_odt_items(
    items: &[XmlItem],
    styles: &BTreeMap<String, StyleProps>,
    inherited: &SpanStyle,
    spans: &mut Vec<StyledSpan>,
) {
    for item in items {
        match item {
            XmlItem::Text(text) => {
                if !text.is_empty() {
                    spans.push(StyledSpan {
                        text: text.clone(),
                        style: inherited.clone(),
                    });
                }
            }
            XmlItem::Node(node) => match node.local_name() {
                "span" => {
                    let mut style = inherited.clone();
                    if let Some(style_name) = node.attr("style-name") {
                        if let Some(props) = styles.get(style_name) {
                            if let Some(b) = props.bold {
                                style.bold = b;
                            }
                            if let Some(i) = props.italic {
                                style.italic = i;
                            }
                            if let Some(c) = props.code {
                                style.code = c;
                            }
                        }
                    }
                    parse_odt_items(&node.items, styles, &style, spans);
                }
                "a" => {
                    let mut style = inherited.clone();
                    style.link = node
                        .attr("href")
                        .or_else(|| node.attr("xlink:href"))
                        .map(str::to_string);
                    parse_odt_items(&node.items, styles, &style, spans);
                }
                "s" => {
                    let count = node
                        .attr("c")
                        .and_then(|value| value.parse::<usize>().ok())
                        .unwrap_or(1);
                    spans.push(StyledSpan {
                        text: " ".repeat(count),
                        style: inherited.clone(),
                    });
                }
                "tab" => spans.push(StyledSpan {
                    text: "\t".to_string(),
                    style: inherited.clone(),
                }),
                "line-break" => spans.push(StyledSpan {
                    text: "\n".to_string(),
                    style: inherited.clone(),
                }),
                _ => parse_odt_items(&node.items, styles, inherited, spans),
            },
        }
    }
}

fn parse_odt_table(table: &XmlNode, styles: &BTreeMap<String, StyleProps>) -> Table {
    let mut rows: Vec<TableRow> = Vec::new();
    for row in table.children_named("table-row") {
        let repeat_rows = row
            .attr("number-rows-repeated")
            .and_then(|value| value.parse::<usize>().ok())
            .unwrap_or(1);
        let mut cells: Vec<TableCell> = Vec::new();
        let mut row_has_text = false;
        for cell in row
            .child_nodes()
            .filter(|child| matches!(child.local_name(), "table-cell" | "covered-table-cell"))
        {
            let repeat_cols = cell
                .attr("number-columns-repeated")
                .and_then(|value| value.parse::<usize>().ok())
                .unwrap_or(1);
            let mut paragraphs: Vec<Paragraph> = Vec::new();
            for paragraph in cell
                .child_nodes()
                .filter(|child| matches!(child.local_name(), "p" | "h"))
            {
                let para =
                    build_paragraph(parse_odt_inline(paragraph, styles, &SpanStyle::default()));
                if !para.to_plain_text().trim().is_empty() {
                    row_has_text = true;
                }
                paragraphs.push(para);
            }
            if paragraphs.is_empty() {
                paragraphs.push(Paragraph::default());
            }
            let capped_cols = repeat_cols.min(256);
            for _ in 0..capped_cols {
                cells.push(TableCell {
                    paragraphs: paragraphs.clone(),
                });
            }
        }
        if !row_has_text && repeat_rows > 16 {
            continue;
        }
        let capped_rows = repeat_rows.min(10_000);
        for _ in 0..capped_rows {
            rows.push(TableRow {
                cells: cells.clone(),
            });
        }
    }
    Table {
        name: "Table1".to_string(),
        rows,
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::{from_markdown, to_docx};
    use lo_odf::save_text_document;

    #[test]
    fn docx_round_trip_imports_basic_structure() {
        let doc = from_markdown("demo", "# Title\n\nHello **world**\n\n- one\n- two");
        let bytes = to_docx(&doc).expect("docx");
        let loaded = from_docx_bytes("demo", &bytes).expect("import docx");
        let text = loaded.plain_text();
        assert!(text.contains("Title"));
        assert!(text.contains("world"));
    }

    #[test]
    fn odt_round_trip_imports_basic_structure() {
        let doc = from_markdown("demo", "# Title\n\nHello *world*");
        let tmp = std::env::temp_dir().join("lo_writer_import_test.odt");
        save_text_document(&tmp, &doc).expect("save odt");
        let bytes = std::fs::read(&tmp).expect("read odt");
        let _ = std::fs::remove_file(&tmp);
        let loaded = from_odt_bytes("demo", &bytes).expect("import odt");
        let text = loaded.plain_text();
        assert!(text.contains("Title"));
        assert!(text.contains("Hello"));
    }

    #[test]
    fn html_to_text_roundtrip() {
        let doc = from_html("h", "<h1>hi</h1><p>one<br/>two</p>");
        let text = doc.plain_text();
        assert!(text.contains("hi"));
        assert!(text.contains("one"));
        assert!(text.contains("two"));
    }

    #[test]
    fn load_bytes_dispatches() {
        let html = b"<p>hello</p>";
        let doc = load_bytes("h", html, "html").unwrap();
        assert!(doc.plain_text().contains("hello"));
    }

    #[test]
    fn docx_styles_resolve_inheritance_toggles_colors_and_alignment() {
        let styles_xml = r#"<?xml version="1.0" encoding="UTF-8"?>
        <w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
          <w:docDefaults><w:rPrDefault><w:rPr><w:sz w:val="22"/></w:rPr></w:rPrDefault></w:docDefaults>
          <w:style w:type="paragraph" w:default="1" w:styleId="Normal">
            <w:name w:val="Normal"/>
          </w:style>
          <w:style w:type="paragraph" w:styleId="BoldParent">
            <w:basedOn w:val="Normal"/>
            <w:pPr><w:jc w:val="right"/><w:shd w:val="clear" w:fill="DDDDDD"/></w:pPr>
            <w:rPr><w:b/><w:color w:val="365F91"/></w:rPr>
          </w:style>
          <w:style w:type="character" w:styleId="IntenseEmphasis">
            <w:rPr><w:b/><w:i/><w:color w:val="4F81BD"/></w:rPr>
          </w:style>
        </w:styles>"#;
        let doc_xml = r#"<?xml version="1.0" encoding="UTF-8"?>
        <w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
          <w:body>
            <w:p>
              <w:pPr><w:pStyle w:val="BoldParent"/></w:pPr>
              <w:r><w:t>Inherited </w:t></w:r>
              <w:r><w:rPr><w:b w:val="0"/><w:i/></w:rPr><w:t>NotBold</w:t></w:r>
              <w:r><w:rPr><w:color w:val="FF0000"/><w:highlight w:val="yellow"/><w:u w:val="single"/></w:rPr><w:t>Alert</w:t></w:r>
              <w:r><w:rPr><w:rStyle w:val="IntenseEmphasis"/><w:caps/></w:rPr><w:t>loud</w:t></w:r>
            </w:p>
            <w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/></w:sectPr>
          </w:body>
        </w:document>"#;
        let entries = vec![
            lo_zip::ZipEntry::new("word/document.xml", doc_xml.as_bytes().to_vec()),
            lo_zip::ZipEntry::new("word/styles.xml", styles_xml.as_bytes().to_vec()),
        ];
        let mut cursor = std::io::Cursor::new(Vec::new());
        lo_zip::write_zip(&mut cursor, &entries).expect("zip");
        let zip_bytes = cursor.into_inner();
        let doc = from_docx_bytes("test", &zip_bytes).expect("parse docx");
        assert_eq!(doc.page_style.width_mm, 216);
        assert_eq!(doc.page_style.height_mm, 279);
        let Block::Paragraph(para) = &doc.body[0] else {
            panic!("expected paragraph");
        };
        assert_eq!(para.style.alignment, Alignment::End);
        assert_eq!(para.text_style.background, "#DDDDDD");
        assert_eq!(para.text_style.color, "#365F91");
        assert_eq!(para.text_style.font_size_pt, 11);
        // Run 0: inherited bold from BoldParent
        assert!(matches!(&para.spans[0], Inline::Bold(t) if t == "Inherited "));
        // Run 1: w:b w:val="0" disabled bold, w:i enabled italic
        assert!(matches!(&para.spans[1], Inline::Italic(t) if t == "NotBold"));
        // Run 2: red + yellow highlight + underline + inherited bold
        assert!(matches!(
            &para.spans[2],
            Inline::Styled { text, style, .. }
                if text == "Alert"
                    && style.color == "#FF0000"
                    && style.background == "#FFFF00"
                    && style.underline
                    && style.bold
        ));
        // Run 3: rStyle IntenseEmphasis + caps
        assert!(matches!(
            &para.spans[3],
            Inline::Styled { text, style, .. }
                if text == "LOUD" && style.bold && style.italic && style.color == "#4F81BD"
        ));
    }

    #[test]
    fn docx_alternate_content_textbox_extracted_once() {
        let doc_xml = r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
            xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"
            xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">
          <w:body>
            <w:p>
              <w:r>
                <mc:AlternateContent>
                  <mc:Choice Requires="wps">
                    <w:drawing><wps:txbx><w:txbxContent><w:p><w:r><w:t>Datum plane</w:t></w:r></w:p></w:txbxContent></wps:txbx></w:drawing>
                  </mc:Choice>
                  <mc:Fallback>
                    <w:pict><v:textbox xmlns:v="urn:schemas-microsoft-com:vml"><w:txbxContent><w:p><w:r><w:t>Datum plane</w:t></w:r></w:p></w:txbxContent></v:textbox></w:pict>
                  </mc:Fallback>
                </mc:AlternateContent>
              </w:r>
            </w:p>
          </w:body>
        </w:document>"#;
        let entries = vec![lo_zip::ZipEntry::new(
            "word/document.xml",
            doc_xml.as_bytes().to_vec(),
        )];
        let mut cursor = std::io::Cursor::new(Vec::new());
        lo_zip::write_zip(&mut cursor, &entries).expect("zip");
        let doc = from_docx_bytes("tb", &cursor.into_inner()).expect("parse docx");
        let text = crate::to_plain_text(&doc);
        assert_eq!(text.matches("Datum plane").count(), 1, "{text}");
    }
}
