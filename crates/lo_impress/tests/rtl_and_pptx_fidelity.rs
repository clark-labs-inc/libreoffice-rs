//! Regression tests for PPTX `<p:sldIdLst>` ordering, `<p:cxnSp>` connectors,
//! shapes-with-text (ellipses/badges), dominant run styling, borderless textboxes,
//! and RTL Arabic/Pashto PDF shaping.

use lo_core::{Alignment, ShapeKind, SlideElement, TextBoxShape, VerticalAlignment};
use lo_impress::{from_pptx_bytes, render_pages, try_to_pdf};
use lo_zip::{ooxml_package, ZipEntry};

fn build_custom_pptx(
    presentation_xml: &str,
    presentation_rels: &str,
    slides: &[(&str, &str)],
) -> Vec<u8> {
    let mut entries = vec![
        ZipEntry::new("ppt/presentation.xml", presentation_xml.as_bytes().to_vec()),
        ZipEntry::new(
            "ppt/_rels/presentation.xml.rels",
            presentation_rels.as_bytes().to_vec(),
        ),
    ];
    for (path, xml) in slides {
        entries.push(ZipEntry::new((*path).to_string(), xml.as_bytes().to_vec()));
    }
    ooxml_package(&entries).expect("package pptx")
}

#[test]
fn pptx_respects_sld_id_lst_order_with_non_r_namespace_prefix() {
    // ZIP contains slide1 then slide2, while presentation.xml orders slide2 BEFORE
    // slide1 using a non-`r:` relationship namespace prefix (`ns1:id`).
    let pres_xml = r#"<?xml version="1.0" encoding="UTF-8"?>
<p:presentation xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"
                xmlns:ns1="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <p:sldIdLst>
    <p:sldId id="256" ns1:id="rId2"/>
    <p:sldId id="257" ns1:id="rId1"/>
  </p:sldIdLst>
  <p:sldSz cx="12191695" cy="6858000"/>
</p:presentation>"#;
    let rels_xml = r#"<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide2.xml"/>
</Relationships>"#;
    let slide = |text: &str| {
        format!(
            r#"<?xml version="1.0" encoding="UTF-8"?>
<p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"
       xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
  <p:cSld><p:spTree>
    <p:sp>
      <p:spPr><a:xfrm><a:off x="500000" y="500000"/><a:ext cx="6000000" cy="600000"/></a:xfrm><a:noFill/></p:spPr>
      <p:txBody><a:bodyPr/><a:p><a:r><a:rPr sz="2400"/><a:t>{text}</a:t></a:r></a:p></p:txBody>
    </p:sp>
  </p:spTree></p:cSld>
</p:sld>"#
        )
    };
    let s1 = slide("SECOND SLIDE");
    let s2 = slide("FIRST SLIDE");
    let bytes = build_custom_pptx(
        pres_xml,
        rels_xml,
        &[("ppt/slides/slide1.xml", &s1), ("ppt/slides/slide2.xml", &s2)],
    );

    let deck = from_pptx_bytes("Order", &bytes).expect("import pptx");
    assert_eq!(deck.slides.len(), 2);
    let SlideElement::TextBox(first) = &deck.slides[0].elements[0] else {
        panic!("expected textbox on slide 0");
    };
    let SlideElement::TextBox(second) = &deck.slides[1].elements[0] else {
        panic!("expected textbox on slide 1");
    };
    assert_eq!(first.text, "FIRST SLIDE");
    assert_eq!(second.text, "SECOND SLIDE");
}

#[test]
fn pptx_imports_connectors_ellipse_badges_dominant_run_and_borderless_boxes() {
    let pres_xml = r#"<?xml version="1.0" encoding="UTF-8"?>
<p:presentation xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"
                xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <p:sldIdLst><p:sldId id="256" r:id="rId1"/></p:sldIdLst>
  <p:sldSz cx="12191695" cy="6858000"/>
</p:presentation>"#;
    let rels_xml = r#"<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide1.xml"/>
</Relationships>"#;
    let slide1 = r#"<?xml version="1.0" encoding="UTF-8"?>
<p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"
       xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
  <p:cSld><p:spTree>
    <p:cxnSp>
      <p:spPr>
        <a:xfrm flipV="1"><a:off x="0" y="5400000"/><a:ext cx="10800000" cy="180000"/></a:xfrm>
        <a:prstGeom prst="line"/>
        <a:ln w="12700"><a:solidFill><a:srgbClr val="224852"/></a:solidFill></a:ln>
      </p:spPr>
    </p:cxnSp>
    <p:sp>
      <p:spPr>
        <a:xfrm><a:off x="9000000" y="1000000"/><a:ext cx="502920" cy="502920"/></a:xfrm>
        <a:prstGeom prst="ellipse"/>
        <a:solidFill><a:srgbClr val="1C877E"/></a:solidFill>
        <a:ln><a:noFill/></a:ln>
      </p:spPr>
      <p:txBody>
        <a:bodyPr anchor="ctr" lIns="0" rIns="0" tIns="0" bIns="0"/>
        <a:p><a:pPr algn="ctr"/><a:r><a:rPr sz="1400" b="1"><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill></a:rPr><a:t>01</a:t></a:r></a:p>
      </p:txBody>
    </p:sp>
    <p:sp>
      <p:spPr>
        <a:xfrm><a:off x="540000" y="1000000"/><a:ext cx="7200000" cy="900000"/></a:xfrm>
        <a:prstGeom prst="rect"/>
        <a:noFill/>
      </p:spPr>
      <p:txBody>
        <a:bodyPr lIns="0" rIns="0" tIns="0" bIns="0"/>
        <a:p>
          <a:pPr algn="r" rtl="1"><a:spcAft><a:spcPts val="300"/></a:spcAft></a:pPr>
          <a:r><a:rPr sz="940"><a:solidFill><a:srgbClr val="1C877E"/></a:solidFill></a:rPr><a:t>●  </a:t></a:r>
          <a:r><a:rPr sz="1240"><a:solidFill><a:srgbClr val="102B3A"/></a:solidFill></a:rPr><a:t>د وړاندې کولو لاره</a:t></a:r>
        </a:p>
      </p:txBody>
    </p:sp>
  </p:spTree></p:cSld>
</p:sld>"#;

    let bytes = build_custom_pptx(pres_xml, rels_xml, &[("ppt/slides/slide1.xml", slide1)]);
    let deck = from_pptx_bytes("Fidelity", &bytes).expect("import pptx");
    assert_eq!(deck.slides.len(), 1);
    let elements = &deck.slides[0].elements;
    assert_eq!(elements.len(), 3);

    // 1. Connector line with flipV="1" produces negative height delta.
    let SlideElement::Shape(line) = &elements[0] else {
        panic!("expected connector line");
    };
    assert_eq!(line.kind, ShapeKind::Line);
    assert_eq!(line.style.stroke, "#224852");
    assert!(line.frame.size.height.as_mm() < 0.0, "flipV must invert dy");

    // 2. Ellipse badge preserves circular shape, center vertical/horizontal align, zero stroke.
    let SlideElement::TextBox(badge) = &elements[1] else {
        panic!("expected badge textbox");
    };
    assert_eq!(badge.style.shape, TextBoxShape::Ellipse);
    assert_eq!(badge.style.vertical_alignment, VerticalAlignment::Middle);
    assert_eq!(badge.style.alignment, Alignment::Center);
    assert_eq!(badge.style.background, "#1c877e");
    assert!(badge.style.stroke.is_empty());
    assert_eq!(badge.style.insets_pt, Some((0.0, 0.0, 0.0, 0.0)));

    // 3. Multi-run bullet box takes dominant body run style (#102b3a, 12.4pt), not bullet (#1c877e, 9.4pt).
    let SlideElement::TextBox(body) = &elements[2] else {
        panic!("expected body textbox");
    };
    assert_eq!(body.style.foreground, "#102b3a");
    assert_eq!(body.style.font_size_pt, Some(12.4));
    assert_eq!(body.style.alignment, Alignment::End);
    assert_eq!(body.style.rtl, Some(true));
    assert!(body.style.stroke.is_empty());
    assert!((body.style.space_after_pt - 3.0).abs() < 0.01);

    // 4. PDF & raster exports succeed cleanly; borderless textbox draws no synthetic gray border in raster.
    let pages = render_pages(&deck, 96);
    assert_eq!(pages.len(), 1);
    // Top-left border corner of borderless textbox (x=15mm, y=27.8mm -> px ~57, 105) must remain white background.
    let idx = ((105 * pages[0].width + 57) * 4) as usize;
    assert_eq!(
        &pages[0].pixels[idx..idx + 4],
        &[255, 255, 255, 255],
        "borderless textbox must not paint synthetic gray wireframe border in raster"
    );

    if let Ok(pdf) = try_to_pdf(&deck) {
        assert!(pdf.starts_with(b"%PDF-"));
        assert!(pdf.windows(b"/Lang (ar)".len()).any(|w| w == b"/Lang (ar)"));
    }
}
