use std::collections::BTreeMap;
use std::path::Path;

use lo_core::{Presentation, Result, ShapeKind, SlideElement, SlideMaster};

use crate::common::{
    content_root_attrs, image_extras, package_document_bytes_with_styles,
    package_document_with_styles, styles_root_attrs_pub, MIME_ODP,
};

struct StyleCollector {
    prefix: &'static str,
    graphic_styles: BTreeMap<String, String>,
    paragraph_styles: BTreeMap<String, String>,
    drawing_page_styles: BTreeMap<String, String>,
    defs: Vec<String>,
}

impl StyleCollector {
    fn new(prefix: &'static str) -> Self {
        Self {
            prefix,
            graphic_styles: BTreeMap::new(),
            paragraph_styles: BTreeMap::new(),
            drawing_page_styles: BTreeMap::new(),
            defs: Vec::new(),
        }
    }

    fn textbox_graphic_style(&mut self, background: &str) -> String {
        let bg = background.trim();
        let key = format!("tb:{bg}");
        if let Some(name) = self.graphic_styles.get(&key) {
            return name.clone();
        }
        let name = format!("{}gr{}", self.prefix, self.graphic_styles.len() + 1);
        let fill_attrs = if bg.is_empty() {
            "draw:fill=\"none\" draw:stroke=\"none\"".to_string()
        } else {
            format!(
                "draw:fill=\"solid\" draw:fill-color=\"{}\" draw:stroke=\"none\"",
                lo_core::escape_attr(bg)
            )
        };
        self.defs.push(format!(
            "<style:style style:name=\"{name}\" style:family=\"graphic\">\
<style:graphic-properties {fill_attrs} draw:auto-grow-height=\"true\" draw:auto-grow-width=\"false\" \
fo:wrap-option=\"wrap\" draw:textarea-horizontal-align=\"left\" draw:textarea-vertical-align=\"top\"/>\
</style:style>"
        ));
        self.graphic_styles.insert(key, name.clone());
        name
    }

    fn shape_graphic_style(&mut self, style: &lo_core::ShapeStyle) -> String {
        let fill = style.fill.trim();
        let stroke = style.stroke.trim();
        let stroke_w = style.stroke_width_mm;
        let key = format!("sh:{fill}:{stroke}:{stroke_w}");
        if let Some(name) = self.graphic_styles.get(&key) {
            return name.clone();
        }
        let name = format!("{}gr{}", self.prefix, self.graphic_styles.len() + 1);
        let fill_attrs = if fill.is_empty() {
            "draw:fill=\"none\"".to_string()
        } else {
            format!(
                "draw:fill=\"solid\" draw:fill-color=\"{}\"",
                lo_core::escape_attr(fill)
            )
        };
        let stroke_attrs = if stroke.is_empty() {
            "draw:stroke=\"none\"".to_string()
        } else {
            let width_mm = stroke_w.max(1);
            format!(
                "draw:stroke=\"solid\" svg:stroke-color=\"{}\" svg:stroke-width=\"{width_mm}mm\"",
                lo_core::escape_attr(stroke)
            )
        };
        self.defs.push(format!(
            "<style:style style:name=\"{name}\" style:family=\"graphic\">\
<style:graphic-properties {fill_attrs} {stroke_attrs}/>\
</style:style>"
        ));
        self.graphic_styles.insert(key, name.clone());
        name
    }

    fn text_paragraph_style(
        &mut self,
        foreground: &str,
        font_size_pt: Option<f32>,
        bold: bool,
    ) -> Option<String> {
        let fg = foreground.trim();
        let sz = font_size_pt.filter(|v| v.is_finite() && *v > 0.0);
        if fg.is_empty() && sz.is_none() && !bold {
            return None;
        }
        let key = format!(
            "{fg}:{}:{bold}",
            sz.map(|v| format!("{v:.1}")).unwrap_or_default()
        );
        if let Some(name) = self.paragraph_styles.get(&key) {
            return Some(name.clone());
        }
        let name = format!("{}p{}", self.prefix, self.paragraph_styles.len() + 1);
        let mut attrs = String::new();
        if !fg.is_empty() {
            attrs.push_str(&format!(" fo:color=\"{}\"", lo_core::escape_attr(fg)));
        }
        if let Some(pt) = sz {
            attrs.push_str(&format!(" fo:font-size=\"{pt:.1}pt\""));
        }
        if bold {
            attrs.push_str(" fo:font-weight=\"bold\"");
        }
        self.defs.push(format!(
            "<style:style style:name=\"{name}\" style:family=\"paragraph\">\
<style:text-properties{attrs}/>\
</style:style>"
        ));
        self.paragraph_styles.insert(key, name.clone());
        Some(name)
    }

    fn drawing_page_style(&mut self, background: Option<&str>, is_master: bool) -> String {
        let bg = background.map(str::trim).filter(|s| !s.is_empty());
        let key = format!("dp:{is_master}:{}", bg.unwrap_or(""));
        if let Some(name) = self.drawing_page_styles.get(&key) {
            return name.clone();
        }
        let name = format!("{}dp{}", self.prefix, self.drawing_page_styles.len() + 1);
        let props = match (is_master, bg) {
            (true, Some(color)) => format!(
                "draw:background-size=\"full\" draw:fill=\"solid\" draw:fill-color=\"{}\"",
                lo_core::escape_attr(color)
            ),
            (true, None) => "draw:background-size=\"full\" draw:fill=\"none\"".to_string(),
            (false, Some(color)) => format!(
                "presentation:background-visible=\"true\" presentation:background-objects-visible=\"true\" \
draw:background-size=\"full\" draw:fill=\"solid\" draw:fill-color=\"{}\"",
                lo_core::escape_attr(color)
            ),
            (false, None) => {
                "presentation:background-visible=\"true\" presentation:background-objects-visible=\"true\""
                    .to_string()
            }
        };
        self.defs.push(format!(
            "<style:style style:name=\"{name}\" style:family=\"drawing-page\">\
<style:drawing-page-properties {props}/>\
</style:style>"
        ));
        self.drawing_page_styles.insert(key, name.clone());
        name
    }
}

fn text_box_body(text: &str, paragraph_style: Option<&str>) -> String {
    // Split on newlines so each line becomes its own paragraph, otherwise
    // LibreOffice renders the entire block as a single wrapped line. If every
    // non-empty line starts with a bullet glyph, emit a real text:list so the
    // PPTX exporter produces proper list items.
    let p_open = match paragraph_style {
        Some(style_name) => format!("<text:p text:style-name=\"{style_name}\">"),
        None => "<text:p>".to_string(),
    };
    let lines: Vec<&str> = text.split('\n').collect();
    let all_bullets = !lines.is_empty()
        && lines
            .iter()
            .filter(|l| !l.trim().is_empty())
            .all(|l| l.trim_start().starts_with("• ") || l.trim_start().starts_with("- "));
    if all_bullets && lines.iter().any(|l| !l.trim().is_empty()) {
        let mut out = String::from("<text:list text:style-name=\"L1\">");
        for line in lines {
            if line.trim().is_empty() {
                continue;
            }
            let stripped = line
                .trim_start()
                .trim_start_matches("• ")
                .trim_start_matches("- ");
            out.push_str("<text:list-item>");
            out.push_str(&p_open);
            out.push_str(&lo_core::escape_text(stripped));
            out.push_str("</text:p></text:list-item>");
        }
        out.push_str("</text:list>");
        out
    } else {
        let mut out = String::new();
        for line in lines {
            out.push_str(&p_open);
            out.push_str(&lo_core::escape_text(line));
            out.push_str("</text:p>");
        }
        out
    }
}

fn text_box_xml(text_box: &lo_core::TextBox, styles: &mut StyleCollector) -> String {
    let gr_style = styles.textbox_graphic_style(&text_box.style.background);
    let p_style = styles.text_paragraph_style(
        &text_box.style.foreground,
        text_box.style.font_size_pt,
        text_box.style.bold,
    );
    format!(
        "<draw:frame draw:style-name=\"{gr_style}\" svg:x=\"{}\" svg:y=\"{}\" svg:width=\"{}\" svg:height=\"{}\"><draw:text-box>{}</draw:text-box></draw:frame>",
        text_box.frame.origin.x.css(),
        text_box.frame.origin.y.css(),
        text_box.frame.size.width.css(),
        text_box.frame.size.height.css(),
        text_box_body(&text_box.text, p_style.as_deref())
    )
}

fn shape_xml(shape: &lo_core::Shape, styles: &mut StyleCollector) -> String {
    let gr_style = styles.shape_graphic_style(&shape.style);
    match shape.kind {
        ShapeKind::Rectangle => format!(
            "<draw:rect draw:style-name=\"{gr_style}\" svg:x=\"{}\" svg:y=\"{}\" svg:width=\"{}\" svg:height=\"{}\"/>",
            shape.frame.origin.x.css(),
            shape.frame.origin.y.css(),
            shape.frame.size.width.css(),
            shape.frame.size.height.css(),
        ),
        ShapeKind::Ellipse => format!(
            "<draw:ellipse draw:style-name=\"{gr_style}\" svg:x=\"{}\" svg:y=\"{}\" svg:width=\"{}\" svg:height=\"{}\"/>",
            shape.frame.origin.x.css(),
            shape.frame.origin.y.css(),
            shape.frame.size.width.css(),
            shape.frame.size.height.css(),
        ),
        ShapeKind::Line => format!(
            "<draw:line draw:style-name=\"{gr_style}\" svg:x1=\"{}\" svg:y1=\"{}\" svg:x2=\"{}\" svg:y2=\"{}\"/>",
            shape.frame.origin.x.css(),
            shape.frame.origin.y.css(),
            (shape.frame.origin.x.as_mm() + shape.frame.size.width.as_mm()).to_string() + "mm",
            (shape.frame.origin.y.as_mm() + shape.frame.size.height.as_mm()).to_string() + "mm",
        ),
    }
}

fn image_xml(image: &lo_core::ImageElement) -> String {
    format!(
        "<draw:frame svg:x=\"{}\" svg:y=\"{}\" svg:width=\"{}\" svg:height=\"{}\"><draw:image xlink:href=\"Pictures/{}\" xlink:type=\"simple\" xlink:show=\"embed\" xlink:actuate=\"onLoad\"/></draw:frame>",
        image.frame.origin.x.css(),
        image.frame.origin.y.css(),
        image.frame.size.width.css(),
        image.frame.size.height.css(),
        lo_core::escape_attr(&image.name)
    )
}

fn element_xml(element: &SlideElement, styles: &mut StyleCollector) -> String {
    match element {
        SlideElement::TextBox(text_box) => text_box_xml(text_box, styles),
        SlideElement::Shape(shape) => shape_xml(shape, styles),
        SlideElement::Image(image) => image_xml(image),
    }
}

fn effective_masters(presentation: &Presentation) -> Vec<SlideMaster> {
    let mut masters = presentation.masters.clone();
    let needs_default = masters.is_empty()
        || presentation.slides.iter().any(|slide| {
            let target = if slide.master_name.is_empty() {
                "Default"
            } else {
                slide.master_name.as_str()
            };
            target == "Default" && !masters.iter().any(|m| m.name == "Default")
        });
    if needs_default {
        masters.insert(
            0,
            SlideMaster {
                name: "Default".to_string(),
                background: None,
                elements: Vec::new(),
            },
        );
    }
    masters
}

pub fn serialize_presentation_styles(presentation: &Presentation) -> String {
    let masters = effective_masters(presentation);
    let mut auto_styles = StyleCollector::new("M");
    let mut master_fragments = Vec::with_capacity(masters.len());

    for master in &masters {
        let dp_attr = if master.background.as_deref().is_some_and(|b| !b.trim().is_empty()) {
            let dp_name = auto_styles.drawing_page_style(master.background.as_deref(), true);
            format!(" draw:style-name=\"{dp_name}\"")
        } else {
            String::new()
        };
        let mut body = String::new();
        for element in &master.elements {
            body.push_str(&element_xml(element, &mut auto_styles));
        }
        let name = lo_core::escape_attr(&master.name);
        if body.is_empty() {
            master_fragments.push(format!(
                "<style:master-page style:name=\"{name}\" style:page-layout-name=\"PL1\"{dp_attr}/>"
            ));
        } else {
            master_fragments.push(format!(
                "<style:master-page style:name=\"{name}\" style:page-layout-name=\"PL1\"{dp_attr}>{body}</style:master-page>"
            ));
        }
    }

    let mut xml = lo_core::XmlBuilder::new();
    xml.declaration();
    xml.open("office:document-styles", &styles_root_attrs_pub());
    xml.open("office:styles", &[]);
    xml.raw(
        r#"<style:style style:name="Standard" style:family="paragraph"><style:text-properties fo:font-size="11pt"/></style:style>"#,
    );
    xml.raw(
        "<text:list-style style:name=\"L1\">\
<text:list-level-style-bullet text:level=\"1\" text:bullet-char=\"•\">\
<style:list-level-properties text:space-before=\"6mm\" text:min-label-width=\"5mm\"/>\
</text:list-level-style-bullet>\
</text:list-style>",
    );
    for layout in &presentation.layouts {
        let layout_name = lo_core::escape_attr(&layout.name);
        if layout.placeholders.is_empty() {
            xml.raw(&format!(
                "<style:presentation-page-layout style:name=\"{layout_name}\"/>"
            ));
        } else {
            let mut ph_xml = String::new();
            for ph in &layout.placeholders {
                ph_xml.push_str(&format!(
                    "<presentation:placeholder presentation:object=\"{}\" svg:x=\"{}\" svg:y=\"{}\" svg:width=\"{}\" svg:height=\"{}\"/>",
                    lo_core::escape_attr(&ph.object),
                    ph.frame.origin.x.css(),
                    ph.frame.origin.y.css(),
                    ph.frame.size.width.css(),
                    ph.frame.size.height.css(),
                ));
            }
            xml.raw(&format!(
                "<style:presentation-page-layout style:name=\"{layout_name}\">{ph_xml}</style:presentation-page-layout>"
            ));
        }
    }
    xml.close();

    let w_mm = presentation.page_size.width.as_mm();
    let h_mm = presentation.page_size.height.as_mm();
    let orientation = if h_mm > w_mm { "portrait" } else { "landscape" };
    xml.open("office:automatic-styles", &[]);
    xml.raw(&format!(
        "<style:page-layout style:name=\"PL1\">\
<style:page-layout-properties fo:page-width=\"{}\" fo:page-height=\"{}\" \
fo:margin-top=\"0mm\" fo:margin-bottom=\"0mm\" fo:margin-left=\"0mm\" fo:margin-right=\"0mm\" \
style:print-orientation=\"{orientation}\"/>\
</style:page-layout>",
        presentation.page_size.width.css(),
        presentation.page_size.height.css(),
    ));
    for def in &auto_styles.defs {
        xml.raw(def);
    }
    xml.close();

    xml.open("office:master-styles", &[]);
    for fragment in &master_fragments {
        xml.raw(fragment);
    }
    xml.close();

    xml.close();
    xml.finish()
}

pub fn serialize_presentation_document(presentation: &Presentation) -> String {
    let mut auto_styles = StyleCollector::new("");
    let mut page_fragments = Vec::with_capacity(presentation.slides.len());

    for (index, slide) in presentation.slides.iter().enumerate() {
        let master_name = if slide.master_name.is_empty() {
            "Default"
        } else {
            slide.master_name.as_str()
        };
        let dp_style = auto_styles.drawing_page_style(slide.background.as_deref(), false);
        let layout_attr = match slide.layout_name.as_deref().filter(|s| !s.is_empty()) {
            Some(name) => format!(
                " presentation:presentation-page-layout-name=\"{}\"",
                lo_core::escape_attr(name)
            ),
            None => String::new(),
        };
        let mut body = String::new();
        for element in &slide.elements {
            body.push_str(&element_xml(element, &mut auto_styles));
        }
        if !slide.notes.is_empty() {
            body.push_str(&format!(
                "<presentation:notes><text:p>{}</text:p></presentation:notes>",
                lo_core::escape_text(&slide.notes.join("\n"))
            ));
        }
        page_fragments.push(format!(
            "<draw:page draw:name=\"{}\" draw:id=\"slide{}\" draw:style-name=\"{dp_style}\" draw:master-page-name=\"{}\"{layout_attr}>{body}</draw:page>",
            lo_core::escape_attr(&slide.name),
            index + 1,
            lo_core::escape_attr(master_name),
        ));
    }

    let mut xml = lo_core::XmlBuilder::new();
    xml.declaration();
    xml.open("office:document-content", &content_root_attrs());
    xml.empty("office:scripts", &[]);
    xml.open("office:automatic-styles", &[]);
    for def in &auto_styles.defs {
        xml.raw(def);
    }
    xml.raw(
        "<text:list-style style:name=\"L1\">\
<text:list-level-style-bullet text:level=\"1\" text:bullet-char=\"•\">\
<style:list-level-properties text:space-before=\"6mm\" text:min-label-width=\"5mm\"/>\
</text:list-level-style-bullet>\
</text:list-style>",
    );
    xml.close();
    xml.open("office:body", &[]);
    xml.open("office:presentation", &[]);
    for fragment in &page_fragments {
        xml.raw(fragment);
    }
    xml.close();
    xml.close();
    xml.close();
    xml.finish()
}

pub fn save_presentation_document(
    path: impl AsRef<Path>,
    presentation: &Presentation,
) -> Result<()> {
    let content = serialize_presentation_document(presentation);
    let styles = serialize_presentation_styles(presentation);
    let extras = image_extras(presentation.embedded_images());
    package_document_with_styles(path, MIME_ODP, content, styles, &presentation.meta, extras)
}

pub fn save_presentation_document_bytes(presentation: &Presentation) -> Result<Vec<u8>> {
    let content = serialize_presentation_document(presentation);
    let styles = serialize_presentation_styles(presentation);
    let extras = image_extras(presentation.embedded_images());
    package_document_bytes_with_styles(MIME_ODP, content, styles, &presentation.meta, extras)
}
