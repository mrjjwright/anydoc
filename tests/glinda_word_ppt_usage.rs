//! Representative proof for the Word and PowerPoint operations Glinda will
//! route through the content API.  These tests exercise the public AnyDoc
//! boundary, not parser-private helpers.

use anydoc::model::{SourceNodeKind, TextProjection};
use anydoc::{Format, to_document_with_source};
use std::path::Path;

fn fixture(kind: &str, name: &str) -> Vec<u8> {
    std::fs::read(
        Path::new(env!("CARGO_MANIFEST_DIR")).join("tests/fixtures").join(kind).join(name),
    )
    .unwrap()
}

fn direct_text_is_addressed(projections: &[TextProjection]) -> bool {
    projections.iter().any(|projection| {
        matches!(projection.origin, anydoc::model::ProjectionOrigin::Direct { .. })
            && projection.target.end > projection.target.start
    })
}

fn first_projected_paragraph(
    parsed: &anydoc::model::DocumentWithSource,
) -> &anydoc::model::SourceNode {
    let locator =
        &parsed.source.projections.first().expect("fixture has projected text").target.paragraph;
    parsed
        .source
        .nodes
        .iter()
        .find(|node| node.locator == *locator)
        .expect("projected paragraph has a source node")
}

fn paragraph_with_two_projected_runs(
    parsed: &anydoc::model::DocumentWithSource,
) -> &anydoc::model::SourceNode {
    parsed
        .source
        .nodes
        .iter()
        .find(|paragraph| {
            paragraph.locator.kind == SourceNodeKind::Paragraph
                && parsed
                    .source
                    .projections
                    .iter()
                    .filter(|projection| projection.target.paragraph == paragraph.locator)
                    .count()
                    == 2
        })
        .expect("fixture has a two-run projected paragraph")
}

#[test]
fn docx_convenience_read_has_semantic_text_and_native_addresses() {
    let bytes = fixture("docx", "handmade-rich.docx");
    let parsed = to_document_with_source(&bytes, Format::Docx).unwrap();

    assert!(!parsed.document.blocks.is_empty(), "semantic document is readable");
    assert!(
        parsed.source.nodes.iter().any(|node| node.locator.kind == SourceNodeKind::Paragraph),
        "paragraphs have native addresses"
    );
    assert!(
        parsed.source.nodes.iter().any(|node| node.locator.kind == SourceNodeKind::Run),
        "runs have native addresses"
    );
    assert!(direct_text_is_addressed(&parsed.source.projections));
}

#[test]
fn docx_translation_markers_rebuild_the_addressed_runs_only() {
    let bytes = fixture("docx", "handmade-rich.docx");
    let parsed = to_document_with_source(&bytes, Format::Docx).unwrap();
    let paragraph = first_projected_paragraph(&parsed);

    let output =
        anydoc::docx_replace_paragraph_marked(&bytes, &paragraph.locator, "translated paragraph")
            .unwrap();
    let reopened = to_document_with_source(&output, Format::Docx).unwrap();

    assert!(
        reopened.source.nodes.iter().any(|node| {
            node.locator.kind == SourceNodeKind::Paragraph
                && node.locator.part == paragraph.locator.part
                && node.locator.native_id == paragraph.locator.native_id
        }),
        "the addressed paragraph remains addressable after translation"
    );
    assert_eq!(anydoc::docx_parse_canonical_runs("[g0]a[/g0][g1]b[/g1]", 2).unwrap().len(), 2);
    assert!(anydoc::docx_parse_canonical_runs("[g0]a[g1]b[/g0][/g1]", 2).is_err());
}

#[test]
fn legacy_doc_reads_text_outside_the_main_story() {
    let bytes = fixture("doc", "text.doc");
    let markdown = anydoc::to_markdown_bytes(&bytes, Format::Doc).unwrap();
    assert!(markdown.contains("###### Text boxes"));
    assert!(markdown.contains("Inside the text box."));
}

#[test]
fn pptx_read_uses_presentation_order_and_retains_slide_shape_run_and_asset_evidence() {
    let bytes = fixture("pptx", "pres.pptx");
    let parsed = to_document_with_source(&bytes, Format::Pptx).unwrap();
    let slides: Vec<_> = parsed
        .source
        .nodes
        .iter()
        .filter(|node| node.locator.kind == SourceNodeKind::Slide)
        .collect();

    assert!(slides.len() >= 2);
    assert_eq!(slides[0].locator.path, vec![0], "first slide follows p:sldIdLst order");
    assert_eq!(slides[1].locator.path, vec![1], "second slide follows p:sldIdLst order");
    for kind in [SourceNodeKind::Shape, SourceNodeKind::Paragraph, SourceNodeKind::Run] {
        assert!(parsed.source.nodes.iter().any(|node| node.locator.kind == kind));
    }
    let asset_fixture =
        to_document_with_source(&fixture("pptx", "handmade-order.pptx"), Format::Pptx).unwrap();
    assert!(!asset_fixture.document.assets.is_empty(), "embedded PowerPoint assets are retained");
    assert!(direct_text_is_addressed(&parsed.source.projections));
}

#[test]
fn pptx_translation_markers_reopen_and_reject_crossed_markers() {
    let bytes = fixture("pptx", "handmade-inherit.pptx");
    let parsed = to_document_with_source(&bytes, Format::Pptx).unwrap();
    let paragraph = paragraph_with_two_projected_runs(&parsed);

    let (output, ledger) = anydoc::presentation::pptx_replace_paragraph_text(
        &bytes,
        &paragraph.locator,
        "[g1]translated second[/g1][g0]translated first[/g0]",
    )
    .unwrap();
    assert!(ledger.entries.iter().any(|entry| !entry.byte_identical));
    to_document_with_source(&output, Format::Pptx).unwrap();
    assert!(
        anydoc::presentation::pptx_replace_paragraph_text(
            &bytes,
            &paragraph.locator,
            "[g999]foreign[/g999]",
        )
        .is_err()
    );
}
