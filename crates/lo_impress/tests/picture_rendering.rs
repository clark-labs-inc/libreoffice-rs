use lo_core::{ImageElement, Length, Presentation, RasterImage, Rect, Rgba, Slide, SlideElement};
use lo_zip::{ooxml_package, ZipEntry};

fn picture() -> ImageElement {
    ImageElement {
        name: "image1.png".into(), mime_type: "image/png".into(),
        data: RasterImage::new(8, 8, Rgba::rgba(12, 34, 200, 255)).encode_png(),
        frame: Rect::new(Length::mm(0.0), Length::mm(0.0), Length::mm(280.0), Length::mm(157.5)),
        alt: "Blue control".into(),
    }
}

fn deck() -> Presentation {
    let mut deck = Presentation::new("Image control");
    deck.slides.push(Slide { elements: vec![SlideElement::Image(picture())], ..Slide::default() });
    deck
}

#[test]
fn picture_pixels_survive_raster_export() {
    let pages = lo_impress::render_pages(&deck(), 96);
    let page = &pages[0];
    let center = ((page.height / 2 * page.width + page.width / 2) * 4) as usize;
    assert_eq!(&page.pixels[center..center + 4], &[12, 34, 200, 255]);
}

#[test]
fn picture_pixels_are_embedded_in_pdf() {
    let pdf = lo_impress::to_pdf(&deck());
    assert!(pdf.windows(b"/Subtype /Image".len()).any(|b| b == b"/Subtype /Image"));
    assert!(!pdf.windows(b"[image:".len()).any(|b| b == b"[image:"));
}

#[test]
fn large_png_picture_in_pdf_uses_flate_compression() {
    let mut deck = Presentation::new("Compressed image");
    let big = RasterImage::new(512, 512, Rgba::rgba(30, 60, 120, 255)).encode_png();
    deck.slides.push(Slide {
        elements: vec![SlideElement::Image(ImageElement {
            name: "big.png".into(),
            mime_type: "image/png".into(),
            data: big,
            frame: Rect::new(
                Length::mm(0.0),
                Length::mm(0.0),
                Length::mm(280.0),
                Length::mm(157.5),
            ),
            alt: String::new(),
        })],
        ..Slide::default()
    });
    let pdf = lo_impress::try_to_pdf(&deck).expect("pdf");
    // Uncompressed 512x512x3 RGB is 786,432 bytes; FlateDecode compresses solid/UI
    // images to a few kilobytes.
    assert!(
        pdf.windows(b"/Filter /FlateDecode".len())
            .any(|b| b == b"/Filter /FlateDecode"),
        "expected FlateDecode image stream"
    );
    assert!(
        pdf.len() < 32_768,
        "expected compressed PDF well under 32 KiB, got {} bytes",
        pdf.len()
    );
}

#[test]
fn pptx_picture_relationship_loads_bytes_and_slide_size() {
    let entries = vec![
        ZipEntry::new("ppt/presentation.xml", br#"<p:presentation xmlns:p="p" xmlns:r="r"><p:sldIdLst><p:sldId id="256" r:id="rId1"/></p:sldIdLst><p:sldSz cx="12192000" cy="6858000"/></p:presentation>"#.to_vec()),
        ZipEntry::new("ppt/_rels/presentation.xml.rels", br#"<Relationships><Relationship Id="rId1" Target="slides/slide1.xml"/></Relationships>"#.to_vec()),
        ZipEntry::new("ppt/slides/slide1.xml", br#"<p:sld xmlns:p="p" xmlns:a="a" xmlns:r="r"><p:cSld><p:spTree><p:pic><p:nvPicPr><p:cNvPr id="2" name="image1.png" descr="Blue control"/></p:nvPicPr><p:blipFill><a:blip r:embed="rId2"/><a:stretch><a:fillRect/></a:stretch></p:blipFill><p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="12192000" cy="6858000"/></a:xfrm></p:spPr></p:pic></p:spTree></p:cSld></p:sld>"#.to_vec()),
        ZipEntry::new("ppt/slides/_rels/slide1.xml.rels", br#"<Relationships><Relationship Id="rId2" Target="../media/image1.png" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image"/></Relationships>"#.to_vec()),
        ZipEntry::new("ppt/media/image1.png", picture().data),
    ];
    let loaded = lo_impress::from_pptx_bytes("control", &ooxml_package(&entries).unwrap()).unwrap();
    assert_eq!(loaded.slides[0].elements.len(), 1, "p:pic must not be silently discarded");
    let SlideElement::Image(image) = &loaded.slides[0].elements[0] else { panic!("picture element") };
    assert_eq!(image.data, picture().data);
    assert!((loaded.page_size.width.as_mm() - 338.6667).abs() < 0.01);
    assert!((loaded.page_size.height.as_mm() - 190.5).abs() < 0.01);
}

#[test]
fn transparent_picture_keeps_pixels_and_a_pdf_soft_mask() {
    let mut deck = deck();
    let SlideElement::Image(picture) = &mut deck.slides[0].elements[0] else { unreachable!() };
    picture.data = RasterImage::new(8, 8, Rgba::rgba(12, 34, 200, 128)).encode_png();
    let pdf = lo_impress::to_pdf(&deck);
    assert!(pdf.windows(b"/SMask".len()).any(|bytes| bytes == b"/SMask"));
    let pages = lo_impress::render_pages(&deck, 96);
    let page = &pages[0];
    let center = ((page.height / 2 * page.width + page.width / 2) * 4) as usize;
    assert_eq!(&page.pixels[center..center + 4], &[133, 144, 227, 255]);
    if let Ok(directory) = std::env::var("CLARK_RENDERING_EVIDENCE_DIR") {
        std::fs::create_dir_all(&directory).unwrap();
        std::fs::write(std::path::Path::new(&directory).join("transparent-picture.pdf"), &pdf).unwrap();
        std::fs::write(std::path::Path::new(&directory).join("transparent-picture.png"), page.encode_png()).unwrap();
    }
}

#[test]
fn jpeg_is_embedded_without_reencoding() {
    let mut deck = deck();
    let jpeg = RasterImage::new(16, 16, Rgba::rgba(12, 34, 200, 255)).encode_jpeg(90);
    let SlideElement::Image(picture) = &mut deck.slides[0].elements[0] else { unreachable!() };
    picture.data = jpeg.clone();
    picture.mime_type = "image/jpeg".into();
    let pdf = lo_impress::to_pdf(&deck);
    assert!(pdf.windows(jpeg.len()).any(|bytes| bytes == jpeg));
    let pages = lo_impress::render_pages(&deck, 96);
    let page = &pages[0];
    let center = ((page.height / 2 * page.width + page.width / 2) * 4) as usize;
    for (actual, expected) in page.pixels[center..center + 3].iter().zip([12_u8, 34, 200]) {
        assert!((*actual as i16 - expected as i16).abs() <= 5);
    }
}

#[test]
fn pptx_with_emf_wmf_linked_pictures_negative_crop_and_rotated_group_succeeds() {
    // Regression test for issue #5: real-world PPTX decks carry EMF/WMF metafiles,
    // linked blips, negative srcRect padding, and rotated groups. Unrenderable media
    // must be skipped cleanly without failing the slide deck conversion.
    let fake_emf = b"\x01\x00\x00\x00\x6c\x00\x00\x00 EMF header bytes".to_vec();
    let fake_wmf = b"\xd7\xcd\xc6\x9a\x00\x00 WMF header bytes".to_vec();
    let entries = vec![
        ZipEntry::new(
            "ppt/presentation.xml",
            br#"<p:presentation xmlns:p="p" xmlns:r="r"><p:sldIdLst><p:sldId id="256" r:id="rId1"/></p:sldIdLst><p:sldSz cx="9144000" cy="6858000"/></p:presentation>"#.to_vec(),
        ),
        ZipEntry::new(
            "ppt/_rels/presentation.xml.rels",
            br#"<Relationships><Relationship Id="rId1" Target="slides/slide1.xml"/></Relationships>"#.to_vec(),
        ),
        ZipEntry::new(
            "ppt/slides/slide1.xml",
            br#"<p:sld xmlns:p="p" xmlns:a="a" xmlns:r="r"><p:cSld><p:spTree>
                <p:sp><p:spPr><a:xfrm><a:off x="360000" y="360000"/><a:ext cx="7200000" cy="720000"/></a:xfrm></p:spPr><p:txBody><a:p><a:r><a:t>Real Estate Summary</a:t></a:r></a:p></p:txBody></p:sp>
                <p:pic><p:nvPicPr><p:cNvPr id="2" name="image1.png"/></p:nvPicPr><p:blipFill><a:blip r:embed="rId2"/><a:srcRect l="-5000" t="0" r="0" b="0"/></p:blipFill><p:spPr><a:xfrm><a:off x="360000" y="1440000"/><a:ext cx="1440000" cy="1440000"/></a:xfrm></p:spPr></p:pic>
                <p:pic><p:nvPicPr><p:cNvPr id="3" name="image2.emf"/></p:nvPicPr><p:blipFill><a:blip r:embed="rId3"/></p:blipFill><p:spPr><a:xfrm><a:off x="2160000" y="1440000"/><a:ext cx="1440000" cy="1440000"/></a:xfrm></p:spPr></p:pic>
                <p:pic><p:nvPicPr><p:cNvPr id="4" name="image3.wmf"/></p:nvPicPr><p:blipFill><a:blip r:embed="rId4"/></p:blipFill><p:spPr><a:xfrm><a:off x="3960000" y="1440000"/><a:ext cx="1440000" cy="1440000"/></a:xfrm></p:spPr></p:pic>
                <p:pic><p:nvPicPr><p:cNvPr id="5" name="linked.png"/></p:nvPicPr><p:blipFill><a:blip r:link="rId5"/></p:blipFill><p:spPr><a:xfrm><a:off x="5760000" y="1440000"/><a:ext cx="1440000" cy="1440000"/></a:xfrm></p:spPr></p:pic>
                <p:grpSp><p:grpSpPr><a:xfrm rot="5400000"><a:off x="360000" y="3600000"/><a:ext cx="1440000" cy="720000"/><a:chOff x="0" y="0"/><a:chExt cx="1440000" cy="720000"/></a:xfrm></p:grpSpPr><p:sp><p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1440000" cy="720000"/></a:xfrm></p:spPr><p:txBody><a:p><a:r><a:t>Grouped Callout</a:t></a:r></a:p></p:txBody></p:sp></p:grpSp>
            </p:spTree></p:cSld></p:sld>"#.to_vec(),
        ),
        ZipEntry::new(
            "ppt/slides/_rels/slide1.xml.rels",
            br#"<Relationships>
                <Relationship Id="rId2" Target="../media/image1.png" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image"/>
                <Relationship Id="rId3" Target="../media/image2.emf" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image"/>
                <Relationship Id="rId4" Target="../media/image3.wmf" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image"/>
                <Relationship Id="rId5" Target="https://example.com/linked.png" TargetMode="External" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image"/>
            </Relationships>"#.to_vec(),
        ),
        ZipEntry::new("ppt/media/image1.png", picture().data),
        ZipEntry::new("ppt/media/image2.emf", fake_emf),
        ZipEntry::new("ppt/media/image3.wmf", fake_wmf),
    ];
    let pptx = ooxml_package(&entries).expect("package pptx");
    let loaded = lo_impress::from_pptx_bytes("emf-deck", &pptx).expect("PPTX with EMF/WMF must parse");
    // Valid PNG image + two textboxes survived; EMF/WMF/linked pictures were skipped cleanly.
    let image_count = loaded.slides[0]
        .elements
        .iter()
        .filter(|e| matches!(e, SlideElement::Image(_)))
        .count();
    assert_eq!(image_count, 1, "valid PNG must be preserved while EMF/WMF/linked are skipped");
    let pdf = lo_impress::try_to_pdf(&loaded).expect("PDF conversion must succeed");
    assert!(pdf.starts_with(b"%PDF-"));
    assert!(pdf.windows(b"/Subtype /Image".len()).any(|w| w == b"/Subtype /Image"));
    let parsed = lo_core::parse_pdf(&pdf).expect("parse pdf");
    let text = parsed.extract_text();
    let normalized: String = text.split_whitespace().collect::<Vec<_>>().join(" ");
    assert!(normalized.contains("Real Estate Summary"), "{text}");
    assert!(normalized.contains("Grouped Callout"), "{text}");
}
