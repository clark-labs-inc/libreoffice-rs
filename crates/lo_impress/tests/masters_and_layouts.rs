use lo_core::{parse_xml_document, RasterImage, Rgba, SlideElement};
use lo_zip::{ooxml_package, ZipArchive, ZipEntry};

fn mm_to_emu(mm: f32) -> i64 {
    (mm * 36_000.0).round() as i64
}

fn tiny_logo_png() -> Vec<u8> {
    RasterImage::new(8, 8, Rgba::rgba(220, 60, 40, 255)).encode_png()
}

fn build_issue3_pptx() -> Vec<u8> {
    // 16:9 widescreen deck (338.67mm x 190.5mm = 12192000 x 6858000 EMU)
    let entries = vec![
        ZipEntry::new(
            "ppt/presentation.xml",
            br#"<p:presentation xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
                <p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rIdMaster1"/></p:sldMasterIdLst>
                <p:sldIdLst>
                    <p:sldId id="256" r:id="rId1"/>
                    <p:sldId id="257" r:id="rId2"/>
                </p:sldIdLst>
                <p:sldSz cx="12192000" cy="6858000"/>
            </p:presentation>"#
                .to_vec(),
        ),
        ZipEntry::new(
            "ppt/_rels/presentation.xml.rels",
            br#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
                <Relationship Id="rIdMaster1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="slideMasters/slideMaster1.xml"/>
                <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide1.xml"/>
                <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide2.xml"/>
            </Relationships>"#
                .to_vec(),
        ),
        ZipEntry::new(
            "ppt/theme/theme1.xml",
            br#"<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Corporate">
                <a:themeElements>
                    <a:clrScheme name="Corporate">
                        <a:dk1><a:srgbClr val="111827"/></a:dk1>
                        <a:lt1><a:srgbClr val="1E293B"/></a:lt1>
                        <a:dk2><a:srgbClr val="334155"/></a:dk2>
                        <a:lt2><a:srgbClr val="F8FAFC"/></a:lt2>
                        <a:accent1><a:srgbClr val="3B82F6"/></a:accent1>
                    </a:clrScheme>
                </a:themeElements>
            </a:theme>"#
                .to_vec(),
        ),
        ZipEntry::new(
            "ppt/slideMasters/slideMaster1.xml",
            format!(
                r#"<p:sldMaster xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
                    <p:cSld name="CorporateMaster">
                        <p:bg><p:bgPr><a:solidFill><a:schemeClr val="bg1"/></a:solidFill></p:bgPr></p:bg>
                        <p:spTree>
                            <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
                            <p:grpSpPr/>
                            <p:sp>
                                <p:nvSpPr><p:cNvPr id="2" name="MasterTitle"/><p:cNvSpPr/><p:nvPr><p:ph type="title"/></p:nvPr></p:nvSpPr>
                                <p:spPr><a:xfrm><a:off x="{tx}" y="{ty}"/><a:ext cx="{tw}" cy="{th}"/></a:xfrm></p:spPr>
                                <p:txBody><a:p><a:r><a:rPr><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill></a:rPr><a:t>Click to edit Master title style</a:t></a:r></a:p></p:txBody>
                            </p:sp>
                            <p:sp>
                                <p:nvSpPr><p:cNvPr id="3" name="AccentBar"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
                                <p:spPr>
                                    <a:xfrm><a:off x="0" y="{by}"/><a:ext cx="12192000" cy="{bh}"/></a:xfrm>
                                    <a:prstGeom prst="rect"/>
                                    <a:solidFill><a:schemeClr val="accent1"/></a:solidFill>
                                </p:spPr>
                            </p:sp>
                            <p:sp>
                                <p:nvSpPr><p:cNvPr id="4" name="MasterFooter"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>
                                <p:spPr><a:xfrm><a:off x="{fx}" y="{fy}"/><a:ext cx="{fw}" cy="{fh}"/></a:xfrm></p:spPr>
                                <p:txBody><a:p><a:r><a:rPr><a:solidFill><a:srgbClr val="CBD5E1"/></a:solidFill></a:rPr><a:t>Confidential — Acme Corp</a:t></a:r></a:p></p:txBody>
                            </p:sp>
                            <p:pic>
                                <p:nvPicPr><p:cNvPr id="5" name="logo.png"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr>
                                <p:blipFill><a:blip r:embed="rIdLogo"/></p:blipFill>
                                <p:spPr><a:xfrm><a:off x="{lx}" y="{ly}"/><a:ext cx="{lw}" cy="{lh}"/></a:xfrm></p:spPr>
                            </p:pic>
                        </p:spTree>
                    </p:cSld>
                    <p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1"/>
                </p:sldMaster>"#,
                tx = mm_to_emu(20.0),
                ty = mm_to_emu(15.0),
                tw = mm_to_emu(280.0),
                th = mm_to_emu(24.0),
                by = mm_to_emu(165.0),
                bh = mm_to_emu(2.0),
                fx = mm_to_emu(20.0),
                fy = mm_to_emu(172.0),
                fw = mm_to_emu(180.0),
                fh = mm_to_emu(12.0),
                lx = mm_to_emu(305.0),
                ly = mm_to_emu(170.0),
                lw = mm_to_emu(16.0),
                lh = mm_to_emu(16.0),
            )
            .into_bytes(),
        ),
        ZipEntry::new(
            "ppt/slideMasters/_rels/slideMaster1.xml.rels",
            br#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
                <Relationship Id="rIdTheme" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="../theme/theme1.xml"/>
                <Relationship Id="rIdLogo" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/logo.png"/>
            </Relationships>"#
                .to_vec(),
        ),
        ZipEntry::new("ppt/media/logo.png", tiny_logo_png()),
        ZipEntry::new(
            "ppt/slideLayouts/slideLayout1.xml",
            format!(
                r#"<p:sldLayout xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
                    <p:cSld name="Title and Content">
                        <p:spTree>
                            <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
                            <p:grpSpPr/>
                            <p:sp>
                                <p:nvSpPr><p:cNvPr id="2" name="Title 1"/><p:cNvSpPr/><p:nvPr><p:ph type="title"/></p:nvPr></p:nvSpPr>
                                <p:spPr><a:xfrm><a:off x="{tx}" y="{ty}"/><a:ext cx="{tw}" cy="{th}"/></a:xfrm></p:spPr>
                                <p:txBody><a:p><a:r><a:t>Click to edit title</a:t></a:r></a:p></p:txBody>
                            </p:sp>
                            <p:sp>
                                <p:nvSpPr><p:cNvPr id="3" name="Content 2"/><p:cNvSpPr/><p:nvPr><p:ph type="body" idx="1"/></p:nvPr></p:nvSpPr>
                                <p:spPr><a:xfrm><a:off x="{bx}" y="{by}"/><a:ext cx="{bw}" cy="{bh}"/></a:xfrm></p:spPr>
                                <p:txBody><a:p><a:r><a:rPr><a:solidFill><a:srgbClr val="F1F5F9"/></a:solidFill></a:rPr><a:t>Click to edit text</a:t></a:r></a:p></p:txBody>
                            </p:sp>
                        </p:spTree>
                    </p:cSld>
                </p:sldLayout>"#,
                tx = mm_to_emu(25.0),
                ty = mm_to_emu(18.0),
                tw = mm_to_emu(260.0),
                th = mm_to_emu(28.0),
                bx = mm_to_emu(25.0),
                by = mm_to_emu(55.0),
                bw = mm_to_emu(260.0),
                bh = mm_to_emu(95.0),
            )
            .into_bytes(),
        ),
        ZipEntry::new(
            "ppt/slideLayouts/_rels/slideLayout1.xml.rels",
            br#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
                <Relationship Id="rIdM1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="../slideMasters/slideMaster1.xml"/>
            </Relationships>"#
                .to_vec(),
        ),
        ZipEntry::new(
            "ppt/slideLayouts/slideLayout2.xml",
            format!(
                r#"<p:sldLayout xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
                    <p:cSld name="Section Header">
                        <p:bg><p:bgPr><a:solidFill><a:srgbClr val="0F172A"/></a:solidFill></p:bgPr></p:bg>
                        <p:spTree>
                            <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
                            <p:grpSpPr/>
                            <p:sp>
                                <p:nvSpPr><p:cNvPr id="2" name="SectionBadge"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>
                                <p:spPr><a:xfrm><a:off x="{sx}" y="{sy}"/><a:ext cx="{sw}" cy="{sh}"/></a:xfrm></p:spPr>
                                <p:txBody><a:p><a:r><a:rPr><a:solidFill><a:srgbClr val="38BDF8"/></a:solidFill></a:rPr><a:t>SECTION</a:t></a:r></a:p></p:txBody>
                            </p:sp>
                            <p:sp>
                                <p:nvSpPr><p:cNvPr id="3" name="CenterTitle"/><p:cNvSpPr/><p:nvPr><p:ph type="ctrTitle"/></p:nvPr></p:nvSpPr>
                                <p:spPr><a:xfrm><a:off x="{cx}" y="{cy}"/><a:ext cx="{cw}" cy="{ch}"/></a:xfrm></p:spPr>
                            </p:sp>
                        </p:spTree>
                    </p:cSld>
                </p:sldLayout>"#,
                sx = mm_to_emu(40.0),
                sy = mm_to_emu(52.0),
                sw = mm_to_emu(80.0),
                sh = mm_to_emu(12.0),
                cx = mm_to_emu(40.0),
                cy = mm_to_emu(70.0),
                cw = mm_to_emu(250.0),
                ch = mm_to_emu(35.0),
            )
            .into_bytes(),
        ),
        ZipEntry::new(
            "ppt/slideLayouts/_rels/slideLayout2.xml.rels",
            br#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
                <Relationship Id="rIdM1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="../slideMasters/slideMaster1.xml"/>
            </Relationships>"#
                .to_vec(),
        ),
        // Slide 1 uses placeholders positioned ONLY by slideLayout1 (empty <p:spPr/>).
        ZipEntry::new(
            "ppt/slides/slide1.xml",
            br#"<p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
                <p:cSld><p:spTree>
                    <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
                    <p:grpSpPr/>
                    <p:sp>
                        <p:nvSpPr><p:cNvPr id="2" name="Title 1"/><p:cNvSpPr/><p:nvPr><p:ph type="title"/></p:nvPr></p:nvSpPr>
                        <p:spPr/>
                        <p:txBody><a:p><a:r><a:t>Quarterly Review</a:t></a:r></a:p></p:txBody>
                    </p:sp>
                    <p:sp>
                        <p:nvSpPr><p:cNvPr id="3" name="Content 2"/><p:cNvSpPr/><p:nvPr><p:ph idx="1"/></p:nvPr></p:nvSpPr>
                        <p:spPr/>
                        <p:txBody><a:p><a:r><a:t>Revenue grew 42% YoY</a:t></a:r></a:p></p:txBody>
                    </p:sp>
                </p:spTree></p:cSld>
            </p:sld>"#
                .to_vec(),
        ),
        ZipEntry::new(
            "ppt/slides/_rels/slide1.xml.rels",
            br#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
                <Relationship Id="rIdL1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>
            </Relationships>"#
                .to_vec(),
        ),
        // Slide 2 uses slideLayout2 with centered title placeholder (no <a:xfrm>).
        ZipEntry::new(
            "ppt/slides/slide2.xml",
            br#"<p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
                <p:cSld><p:spTree>
                    <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
                    <p:grpSpPr/>
                    <p:sp>
                        <p:nvSpPr><p:cNvPr id="2" name="Title 1"/><p:cNvSpPr/><p:nvPr><p:ph type="ctrTitle"/></p:nvPr></p:nvSpPr>
                        <p:spPr/>
                        <p:txBody><a:p><a:r><a:t>Financial Appendix</a:t></a:r></a:p></p:txBody>
                    </p:sp>
                </p:spTree></p:cSld>
            </p:sld>"#
                .to_vec(),
        ),
        ZipEntry::new(
            "ppt/slides/_rels/slide2.xml.rels",
            br#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
                <Relationship Id="rIdL2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout2.xml"/>
            </Relationships>"#
                .to_vec(),
        ),
    ];
    ooxml_package(&entries).expect("package issue3 pptx")
}

#[test]
fn pptx_to_odp_preserves_slide_masters_layouts_and_placeholder_geometry() {
    let pptx = build_issue3_pptx();
    let deck = lo_impress::from_pptx_bytes("issue3", &pptx).expect("import pptx");

    assert_eq!(deck.slides.len(), 2);
    assert!(
        (deck.page_size.width.as_mm() - 338.67).abs() < 0.1
            && (deck.page_size.height.as_mm() - 190.5).abs() < 0.1,
        "unexpected page size: {:?}",
        deck.page_size
    );

    // Master 1 (CorporateMaster) has theme-resolved #1e293b background, footer
    // textbox, accent bar shape, and logo image — and NOT the dummy prompt text.
    let m1 = deck
        .master_for_slide(&deck.slides[0])
        .expect("slide 1 master");
    assert_eq!(m1.background.as_deref(), Some("#1e293b"));
    assert!(
        m1.elements.iter().any(|e| matches!(
            e,
            SlideElement::TextBox(tb) if tb.text.contains("Confidential — Acme Corp")
        )),
        "master footer textbox missing: {:?}",
        m1.elements
    );
    assert!(
        !m1.elements.iter().any(|e| matches!(
            e,
            SlideElement::TextBox(tb) if tb.text.contains("Click to edit")
        )),
        "master dummy prompt must not leak into master elements"
    );
    assert!(
        m1.elements.iter().any(|e| matches!(e, SlideElement::Shape(_))),
        "master decorative shape missing"
    );
    assert!(
        m1.elements.iter().any(|e| matches!(e, SlideElement::Image(_))),
        "master logo image missing"
    );

    // Slide 2 uses layout 2's combined master (#0f172a background + SECTION badge + master footer).
    let m2 = deck
        .master_for_slide(&deck.slides[1])
        .expect("slide 2 master");
    assert_eq!(m2.background.as_deref(), Some("#0f172a"));
    assert!(m2.elements.iter().any(|e| matches!(
        e,
        SlideElement::TextBox(tb) if tb.text.contains("SECTION")
    )));
    assert!(m2.elements.iter().any(|e| matches!(
        e,
        SlideElement::TextBox(tb) if tb.text.contains("Confidential — Acme Corp")
    )));

    // Slide 1 placeholders inherited exact layout coordinates (not collapsed to 0,0).
    let SlideElement::TextBox(s1_title) = &deck.slides[0].elements[0] else {
        panic!("expected slide 1 title textbox");
    };
    assert_eq!(s1_title.text, "Quarterly Review");
    assert!((s1_title.frame.origin.x.as_mm() - 25.0).abs() < 0.1);
    assert!((s1_title.frame.origin.y.as_mm() - 18.0).abs() < 0.1);
    assert!((s1_title.frame.size.width.as_mm() - 260.0).abs() < 0.1);
    assert!((s1_title.frame.size.height.as_mm() - 28.0).abs() < 0.1);
    assert_eq!(s1_title.style.foreground, "#ffffff");

    let SlideElement::TextBox(s1_body) = &deck.slides[0].elements[1] else {
        panic!("expected slide 1 body textbox");
    };
    assert_eq!(s1_body.text, "Revenue grew 42% YoY");
    assert!((s1_body.frame.origin.x.as_mm() - 25.0).abs() < 0.1);
    assert!((s1_body.frame.origin.y.as_mm() - 55.0).abs() < 0.1);
    assert!((s1_body.frame.size.width.as_mm() - 260.0).abs() < 0.1);
    assert!((s1_body.frame.size.height.as_mm() - 95.0).abs() < 0.1);
    assert_eq!(s1_body.style.foreground, "#f1f5f9");

    // Slide 2 ctrTitle inherited layout 2's centered coordinates.
    let SlideElement::TextBox(s2_title) = &deck.slides[1].elements[0] else {
        panic!("expected slide 2 title textbox");
    };
    assert_eq!(s2_title.text, "Financial Appendix");
    assert!((s2_title.frame.origin.x.as_mm() - 40.0).abs() < 0.1);
    assert!((s2_title.frame.origin.y.as_mm() - 70.0).abs() < 0.1);
    assert!((s2_title.frame.size.width.as_mm() - 250.0).abs() < 0.1);
    assert!((s2_title.frame.size.height.as_mm() - 35.0).abs() < 0.1);

    // Export to ODP and inspect the ODF archive directly.
    let odp = lo_impress::save_as(&deck, "odp").expect("save odp");
    let zip = ZipArchive::new(&odp).expect("open odp zip");
    let styles_xml = zip.read_string("styles.xml").expect("styles.xml");
    let content_xml = zip.read_string("content.xml").expect("content.xml");
    let manifest_xml = zip
        .read_string("META-INF/manifest.xml")
        .expect("manifest.xml");

    // Verify valid XML + ODF master pages, backgrounds, layouts, and images.
    let _ = parse_xml_document(&styles_xml).expect("styles.xml must parse cleanly");
    let _ = parse_xml_document(&content_xml).expect("content.xml must parse cleanly");
    assert!(styles_xml.contains("draw:fill-color=\"#1e293b\""), "{styles_xml}");
    assert!(styles_xml.contains("draw:fill-color=\"#0f172a\""), "{styles_xml}");
    assert!(styles_xml.contains("Confidential — Acme Corp"), "{styles_xml}");
    assert!(styles_xml.contains("SECTION"), "{styles_xml}");
    assert!(!styles_xml.contains("Click to edit"), "{styles_xml}");
    assert!(
        styles_xml.contains("<style:presentation-page-layout"),
        "{styles_xml}"
    );
    assert!(
        styles_xml.contains("<presentation:placeholder presentation:object=\"title\""),
        "{styles_xml}"
    );
    assert!(
        styles_xml.contains("fo:page-width=\"338.67mm\""),
        "{styles_xml}"
    );
    assert!(zip.contains("Pictures/logo.png"), "master logo must be packaged");
    assert!(
        manifest_xml.contains("Pictures/logo.png"),
        "master logo must be listed in manifest.xml"
    );

    // Verify content.xml links pages to their masters/layouts and keeps layout positions.
    assert!(
        content_xml.contains("draw:master-page-name=\"CorporateMaster\""),
        "{content_xml}"
    );
    assert!(
        content_xml.contains("presentation:presentation-page-layout-name="),
        "{content_xml}"
    );
    assert!(
        content_xml.contains(
            "svg:x=\"25.00mm\" svg:y=\"18.00mm\" svg:width=\"260.00mm\" svg:height=\"28.00mm\""
        ),
        "{content_xml}"
    );
    assert!(
        content_xml.contains(
            "svg:x=\"25.00mm\" svg:y=\"55.00mm\" svg:width=\"260.00mm\" svg:height=\"95.00mm\""
        ),
        "{content_xml}"
    );

    // Round-trip ODP -> Presentation -> PDF & Raster preserves everything.
    let reloaded = lo_impress::from_odp_bytes("reloaded", &odp).expect("reimport odp");
    assert_eq!(reloaded.slides.len(), 2);
    assert_eq!(
        reloaded.effective_background(&reloaded.slides[0]),
        Some("#1e293b")
    );
    assert_eq!(
        reloaded.effective_background(&reloaded.slides[1]),
        Some("#0f172a")
    );
    assert_eq!(reloaded.layouts.len(), 2);
    let r_m1 = reloaded
        .master_for_slide(&reloaded.slides[0])
        .expect("reloaded master 1");
    assert!(r_m1.elements.iter().any(|e| matches!(
        e,
        SlideElement::TextBox(tb) if tb.text.contains("Confidential — Acme Corp")
    )));
    assert!(r_m1
        .elements
        .iter()
        .any(|e| matches!(e, SlideElement::Image(_))));

    // Verify PDF rendering from the reloaded ODP includes master text & slide text.
    let pdf = lo_impress::try_to_pdf(&reloaded).expect("odp to pdf");
    let parsed_pdf = lo_core::parse_pdf(&pdf).expect("parse pdf");
    let pdf_text = parsed_pdf.extract_text();
    assert!(pdf_text.contains("Confidential"), "{pdf_text}");
    assert!(pdf_text.contains("Quarterly Review"), "{pdf_text}");
    assert!(pdf_text.contains("Revenue grew 42% YoY"), "{pdf_text}");
    assert!(pdf_text.contains("SECTION"), "{pdf_text}");
    assert!(pdf_text.contains("Financial Appendix"), "{pdf_text}");

    // Verify raster rendering paints the master/layout background colors.
    let pages = lo_impress::render_pages(&reloaded, 72);
    assert_eq!(pages.len(), 2);
    // Corner pixel (2, 2) is background margin on both slides.
    let corner_idx = ((2 * pages[0].width + 2) * 4) as usize;
    assert_eq!(&pages[0].pixels[corner_idx..corner_idx + 3], &[0x1e, 0x29, 0x3b]);
    let corner_idx2 = ((2 * pages[1].width + 2) * 4) as usize;
    assert_eq!(&pages[1].pixels[corner_idx2..corner_idx2 + 3], &[0x0f, 0x17, 0x2a]);
}

#[test]
fn show_master_sp_zero_hides_master_chrome_on_slide() {
    let entries = vec![
        ZipEntry::new(
            "ppt/presentation.xml",
            br#"<p:presentation xmlns:p="p" xmlns:r="r"><p:sldIdLst><p:sldId id="256" r:id="rId1"/></p:sldIdLst></p:presentation>"#.to_vec(),
        ),
        ZipEntry::new(
            "ppt/_rels/presentation.xml.rels",
            br#"<Relationships><Relationship Id="rId1" Target="slides/slide1.xml"/></Relationships>"#.to_vec(),
        ),
        ZipEntry::new(
            "ppt/slideMasters/slideMaster1.xml",
            br#"<p:sldMaster xmlns:p="p" xmlns:a="a"><p:cSld name="MainMaster">
                <p:bg><p:bgPr><a:solidFill><a:srgbClr val="223344"/></a:solidFill></p:bgPr></p:bg>
                <p:spTree><p:sp><p:nvSpPr><p:cNvPr id="2" name="Footer"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
                <p:spPr><a:xfrm><a:off x="360000" y="6000000"/><a:ext cx="3600000" cy="360000"/></a:xfrm></p:spPr>
                <p:txBody><a:p><a:r><a:t>Hidden Master Footer</a:t></a:r></a:p></p:txBody></p:sp></p:spTree>
            </p:cSld></p:sldMaster>"#.to_vec(),
        ),
        ZipEntry::new(
            "ppt/slideLayouts/slideLayout1.xml",
            br#"<p:sldLayout xmlns:p="p" xmlns:a="a"><p:cSld name="Blank"><p:spTree/></p:cSld></p:sldLayout>"#.to_vec(),
        ),
        ZipEntry::new(
            "ppt/slideLayouts/_rels/slideLayout1.xml.rels",
            br#"<Relationships><Relationship Id="rId1" Target="../slideMasters/slideMaster1.xml"/></Relationships>"#.to_vec(),
        ),
        ZipEntry::new(
            "ppt/slides/slide1.xml",
            br#"<p:sld xmlns:p="p" xmlns:a="a" showMasterSp="0"><p:cSld>
                <p:bg><p:bgPr><a:solidFill><a:srgbClr val="EEEEEE"/></a:solidFill></p:bgPr></p:bg>
                <p:spTree><p:sp><p:nvSpPr><p:cNvPr id="2" name="Text"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
                <p:spPr><a:xfrm><a:off x="360000" y="360000"/><a:ext cx="3600000" cy="720000"/></a:xfrm></p:spPr>
                <p:txBody><a:p><a:r><a:t>Clean Slide</a:t></a:r></a:p></p:txBody></p:sp></p:spTree>
            </p:cSld></p:sld>"#.to_vec(),
        ),
        ZipEntry::new(
            "ppt/slides/_rels/slide1.xml.rels",
            br#"<Relationships><Relationship Id="rId1" Target="../slideLayouts/slideLayout1.xml"/></Relationships>"#.to_vec(),
        ),
    ];
    let pptx = ooxml_package(&entries).expect("pptx");
    let deck = lo_impress::from_pptx_bytes("hidden", &pptx).expect("import");
    assert_eq!(deck.effective_background(&deck.slides[0]), Some("#eeeeee"));
    let master = deck.master_for_slide(&deck.slides[0]).expect("blank master");
    assert!(master.elements.is_empty(), "showMasterSp=0 must hide master elements");
}

#[test]
fn master_image_is_deduplicated_to_single_pdf_xobject_across_slides() {
    // Regression test for issue #5 follow-up: a multi-slide deck sharing a
    // slide-master PNG logo must embed the image XObject ONCE in the PDF and
    // reference `/Im1 Do` on every slide rather than re-embedding N copies.
    let mut deck = lo_core::Presentation::new("SharedMasterLogo");
    deck.masters.push(lo_core::SlideMaster {
        name: "BrandMaster".to_string(),
        background: Some("#ffffff".to_string()),
        elements: vec![SlideElement::Image(lo_core::ImageElement {
            name: "logo.png".to_string(),
            mime_type: "image/png".to_string(),
            data: tiny_logo_png(),
            frame: lo_core::Rect::new(
                lo_core::Length::mm(240.0),
                lo_core::Length::mm(10.0),
                lo_core::Length::mm(24.0),
                lo_core::Length::mm(24.0),
            ),
            alt: "Brand logo".to_string(),
        })],
    });
    for i in 1..=5 {
        deck.slides.push(lo_core::Slide {
            name: format!("Slide {i}"),
            master_name: "BrandMaster".to_string(),
            elements: vec![SlideElement::TextBox(lo_core::TextBox {
                frame: lo_core::Rect::new(
                    lo_core::Length::mm(20.0),
                    lo_core::Length::mm(20.0),
                    lo_core::Length::mm(200.0),
                    lo_core::Length::mm(20.0),
                ),
                text: format!("Slide {i} Headline"),
                style: lo_core::TextBoxStyle::default(),
            })],
            ..lo_core::Slide::default()
        });
    }

    let pdf = lo_impress::try_to_pdf(&deck).expect("pdf");
    let image_xobject_count = pdf
        .windows(b"/Subtype /Image".len())
        .filter(|w| *w == b"/Subtype /Image")
        .count();
    let draw_count = pdf
        .windows(b"/Im1 Do".len())
        .filter(|w| *w == b"/Im1 Do")
        .count();
    assert_eq!(
        image_xobject_count, 1,
        "master image must be embedded once, not duplicated per slide"
    );
    assert_eq!(
        draw_count, 5,
        "every slide should reference the single shared /Im1 XObject"
    );
}

#[test]
#[ignore = "requires local LibreOffice (soffice) installation"]
fn libreoffice_impress_renders_exported_odp_masters_and_layouts() {
    let pptx = build_issue3_pptx();
    let deck = lo_impress::from_pptx_bytes("issue3", &pptx).expect("import pptx");
    let odp = lo_impress::save_as(&deck, "odp").expect("save odp");
    let dir = std::env::temp_dir().join(format!(
        "lo_impress_issue3_soffice_{}",
        std::process::id()
    ));
    std::fs::create_dir_all(&dir).expect("mkdir");
    let odp_path = dir.join("deck.odp");
    std::fs::write(&odp_path, &odp).expect("write odp");

    let profile = format!("file://{}", dir.join("lo-profile").display());
    let status = std::process::Command::new("soffice")
        .args([
            "--headless",
            &format!("-env:UserInstallation={profile}"),
            "--convert-to",
            "pdf",
            "--outdir",
        ])
        .arg(&dir)
        .arg(&odp_path)
        .status()
        .expect("invoke soffice");
    assert!(status.success(), "soffice failed: {status}");

    let pdf_bytes = std::fs::read(dir.join("deck.pdf")).expect("read soffice pdf");
    let parsed = lo_core::parse_pdf(&pdf_bytes).expect("parse soffice pdf");
    let text = parsed.extract_text();
    println!("=== soffice rendered PDF text ===\n{text}");
    assert!(text.contains("Confidential"), "{text}");
    assert!(text.contains("Quarterly Review"), "{text}");
    assert!(text.contains("Revenue") && text.contains("42%"), "{text}");
    assert!(text.contains("SECTION"), "{text}");
    assert!(text.contains("Financial Appendix"), "{text}");

    // Also render slide 1 to PNG via soffice and verify LibreOffice Impress
    // painted the master #1E293B background fill and the master logo image.
    let status = std::process::Command::new("soffice")
        .args([
            "--headless",
            &format!("-env:UserInstallation={profile}"),
            "--convert-to",
            "png",
            "--outdir",
        ])
        .arg(&dir)
        .arg(&odp_path)
        .status()
        .expect("invoke soffice png");
    assert!(status.success(), "soffice png failed: {status}");
    let png_bytes = std::fs::read(dir.join("deck.png")).expect("read soffice png");
    let img = image::load_from_memory(&png_bytes)
        .expect("decode soffice png")
        .to_rgba8();
    let corner = img.get_pixel(5, 5);
    println!("soffice slide 1 size={}x{}, corner={:?}", img.width(), img.height(), corner);
    assert!(
        (corner[0] as i16 - 0x1e).abs() <= 4
            && (corner[1] as i16 - 0x29).abs() <= 4
            && (corner[2] as i16 - 0x3b).abs() <= 4,
        "LibreOffice Impress did not paint master #1E293B background: {corner:?}"
    );
    let lx = ((313.0 / 338.67) * img.width() as f32).round() as u32;
    let ly = ((178.0 / 190.5) * img.height() as f32).round() as u32;
    let logo_px = img.get_pixel(lx, ly);
    println!("soffice slide 1 logo pixel at ({lx},{ly})={:?}", logo_px);
    assert!(
        (logo_px[0] as i16 - 220).abs() <= 8
            && (logo_px[1] as i16 - 60).abs() <= 8
            && (logo_px[2] as i16 - 40).abs() <= 8,
        "LibreOffice Impress did not render master logo image: {logo_px:?}"
    );
    let _ = std::fs::remove_dir_all(&dir);
}
