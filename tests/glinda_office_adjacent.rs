use anydoc::model::{SourceMetadata, SourceNodeKind};
use anydoc::presentation_analysis::{PptxSlideStatus, pptx_compare, pptx_production_metrics};
use anydoc::{Format, to_document_with_source};
use std::io::{Cursor, Write};

fn pptx_fixture(text: &str, image: &[u8]) -> Vec<u8> {
    let parts: [(&str, &[u8]); 5] = [
        ("ppt/presentation.xml", br#"<p:presentation xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><p:sldSz cx="12192000" cy="6858000"/><p:sldIdLst><p:sldId id="407" r:id="rId1"/></p:sldIdLst></p:presentation>"#),
        ("ppt/_rels/presentation.xml.rels", br#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide1.xml"/></Relationships>"#),
        ("ppt/slides/slide1.xml", b""),
        ("ppt/slides/_rels/slide1.xml.rels", br#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/image1.png"/></Relationships>"#),
        ("ppt/media/image1.png", image),
    ];
    let mut writer = zip::ZipWriter::new(Cursor::new(Vec::new()));
    for (name, bytes) in parts {
        writer.start_file(name, zip::write::SimpleFileOptions::default()).unwrap();
        if name == "ppt/slides/slide1.xml" {
            writer.write_all(format!(r#"<p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><p:cSld><p:spTree><p:sp><p:nvSpPr><p:cNvPr id="12" name="Body"/></p:nvSpPr><p:txBody><a:p><a:r><a:rPr sz="1100"><a:latin typeface="Aptos"/></a:rPr><a:t>{text}</a:t></a:r></a:p></p:txBody></p:sp><p:pic><p:nvPicPr><p:cNvPr id="13" name="Product image" descr="Product"/></p:nvPicPr><p:blipFill><a:blip r:embed="rId2"/></p:blipFill></p:pic></p:spTree></p:cSld><p:transition/></p:sld>"#).as_bytes()).unwrap();
        } else {
            writer.write_all(bytes).unwrap();
        }
    }
    writer.finish().unwrap().into_inner()
}

#[test]
fn pptx_embedded_image_keeps_native_occurrence_and_payload_evidence() {
    let bytes = pptx_fixture("Hello world", b"representative-image-bytes");
    let parsed = to_document_with_source(&bytes, Format::Pptx).unwrap();

    let images: Vec<_> = parsed
        .source
        .nodes
        .iter()
        .filter(|node| node.locator.kind == SourceNodeKind::Image)
        .collect();
    assert!(!images.is_empty(), "the representative deck must contain an image occurrence");
    assert!(images.iter().all(|node| {
        !node.locator.part.is_empty()
            && node.locator.native_id.is_some()
            && matches!(
                &node.metadata,
                Some(SourceMetadata::PptxImage {
                    relationship_id,
                    embedded: true,
                    media_part: Some(media_part),
                }) if !relationship_id.is_empty() && media_part == "ppt/media/image1.png"
            )
    }));

    assert!(!parsed.document.assets.is_empty(), "embedded image bytes must remain available");
    assert!(parsed.document.assets.iter().all(|asset| {
        !asset.bytes.is_empty() && !asset.media_type.is_empty() && !asset.origin_part.is_empty()
    }));
    assert!(parsed.document.assets.iter().any(|asset| asset.origin_part == "ppt/media/image1.png"));
}

#[test]
fn pptx_production_metrics_cover_the_fields_glinda_consumes() {
    let bytes = pptx_fixture("Hello production world", b"image-one");
    let metrics = pptx_production_metrics(&bytes, "deck.pptx").unwrap();
    assert_eq!(metrics.file_name, "deck.pptx");
    assert_eq!(metrics.total_slides, 1);
    assert_eq!(metrics.slide_word_count, 3);
    assert_eq!(metrics.total_word_count, 3);
    assert_eq!(metrics.text_box_count, 1);
    assert_eq!(metrics.image_count, 1);
    assert_eq!(metrics.transition_count, 1);
    assert_eq!(metrics.small_font_run_count, 1);
    assert_eq!(metrics.dense_slide_count, 1);
    assert_eq!(metrics.slide_width_emu, 12_192_000);
    assert_eq!(metrics.slide_height_emu, 6_858_000);
    assert_eq!(metrics.slides[0].locator.native_id.as_deref(), Some("407"));
}

#[test]
fn pptx_comparison_reports_text_and_image_changes_with_native_slides() {
    let original = pptx_fixture("Original text", b"image-one");
    let revised = pptx_fixture("Revised text", b"image-two");
    let same = pptx_compare(&original, &original, "a.pptx", "a.pptx").unwrap();
    assert_eq!(same.changed_slides, 0);
    assert_eq!(same.change_count, 0);

    let compared = pptx_compare(&original, &revised, "a.pptx", "b.pptx").unwrap();
    assert_eq!(compared.changed_slides, 1);
    assert_eq!(compared.slides[0].status, PptxSlideStatus::Changed);
    assert!(compared.slides[0].changes.iter().any(|change| change.kind == "text"));
    assert!(compared.slides[0].changes.iter().any(|change| change.kind == "image-content"));
    assert_eq!(
        compared.slides[0].original.as_ref().unwrap().locator.native_id.as_deref(),
        Some("407")
    );
}

#[test]
fn pptx_source_evidence_is_stable_for_a_second_read() {
    let bytes = std::fs::read("tests/fixtures/pptx/pres.pptx").unwrap();
    let first = to_document_with_source(&bytes, Format::Pptx).unwrap();
    let second = to_document_with_source(&bytes, Format::Pptx).unwrap();

    let first_locators: Vec<_> = first.source.nodes.into_iter().map(|node| node.locator).collect();
    let second_locators: Vec<_> =
        second.source.nodes.into_iter().map(|node| node.locator).collect();
    assert_eq!(first_locators, second_locators);
}
