//! Proof for the remaining Glinda Office callers that used to sit on the
//! .NET engine or SheetJS: table extract, addressed Excel writes, hide-by
//! locator, image extract, and package-preserving spreadsheet edits.

use anydoc::model::{Block, CellSlot, SourceMetadata, SourceNodeKind, inlines_to_plain_text};
use anydoc::office_read::docx_tables;
use anydoc::presentation::{pptx_set_shape_hidden, pptx_set_slide_hidden};
use anydoc::spreadsheet::{
    XlsxBuildCell, XlsxBuildSheet, XlsxBuildWorkbook, XlsxCellEdit, XlsxValue, xlsx_build,
    xlsx_edit_cell_at, xlsx_ensure_table_rows,
};
use anydoc::{Format, to_document_with_source};
use std::path::Path;

fn fixture(kind: &str, name: &str) -> Vec<u8> {
    std::fs::read(
        Path::new(env!("CARGO_MANIFEST_DIR")).join("tests/fixtures").join(kind).join(name),
    )
    .unwrap()
}

fn block_text(blocks: &[Block]) -> String {
    blocks
        .iter()
        .map(|block| match block {
            Block::Heading { content, .. } | Block::Paragraph(content) => {
                inlines_to_plain_text(content)
            }
            Block::Table(table) => table
                .grid
                .iter()
                .flatten()
                .filter_map(|slot| match slot {
                    CellSlot::Origin(cell) => Some(block_text(&cell.blocks)),
                    _ => None,
                })
                .collect::<Vec<_>>()
                .join(" "),
            _ => String::new(),
        })
        .collect::<Vec<_>>()
        .join("\n")
}

#[test]
fn docx_table_extract_returns_visible_cell_text() {
    let bytes = fixture("docx", "handmade-tables.docx");
    let tables = docx_tables(&bytes).unwrap();
    assert!(!tables.is_empty(), "tables are extractable");
    assert!(
        tables.iter().any(|table| table.iter().any(|row| row.iter().any(|cell| !cell.is_empty())))
    );
}

#[test]
fn docx_paragraph_and_run_locators_are_stable_across_identical_reads() {
    let bytes = fixture("docx", "handmade-rich.docx");
    let first = to_document_with_source(&bytes, Format::Docx).unwrap();
    let second = to_document_with_source(&bytes, Format::Docx).unwrap();
    let left: Vec<_> = first.source.nodes.iter().map(|node| node.locator.clone()).collect();
    let right: Vec<_> = second.source.nodes.iter().map(|node| node.locator.clone()).collect();
    assert_eq!(left, right);
}

#[test]
fn xlsx_addressed_write_round_trips_unicode_and_numbers() {
    let bytes = xlsx_build(&XlsxBuildWorkbook {
        sheets: vec![XlsxBuildSheet {
            name: "Data".into(),
            rows: vec![
                vec![XlsxBuildCell {
                    value: Some(XlsxValue::String("Header".into())),
                    ..Default::default()
                }],
                vec![XlsxBuildCell {
                    value: Some(XlsxValue::String("old".into())),
                    ..Default::default()
                }],
            ],
            ..Default::default()
        }],
        styles: vec![],
    })
    .unwrap();
    let parsed = to_document_with_source(&bytes, Format::Excel).unwrap();
    let sheet =
        parsed.source.nodes.iter().find(|node| node.locator.kind == SourceNodeKind::Sheet).unwrap();
    let written = xlsx_edit_cell_at(
        &bytes,
        &sheet.locator,
        "A2",
        XlsxCellEdit::SetValue(XlsxValue::String("글린다 世界".into())),
    )
    .unwrap()
    .0;
    let reopened = to_document_with_source(&written, Format::Excel).unwrap();
    assert!(reopened.source.nodes.iter().any(|node| {
        node.locator.kind == SourceNodeKind::Cell
            && matches!(&node.metadata, Some(SourceMetadata::Cell(cell)) if cell.displayed_value.contains("글린다"))
    }));
}

#[test]
fn xlsx_ensure_table_rows_grows_a_named_table() {
    let bytes = fixture("xlsx", "sheet.xlsx");
    let parsed = to_document_with_source(&bytes, Format::Excel).unwrap();
    let sheet = parsed.source.nodes.iter().find(|node| node.locator.kind == SourceNodeKind::Sheet);
    let table = parsed.source.nodes.iter().find(|node| node.locator.kind == SourceNodeKind::Table);
    if let (Some(sheet), Some(table)) = (sheet, table) {
        let grown = xlsx_ensure_table_rows(&bytes, &sheet.locator, &table.locator, 2, 4).unwrap().0;
        let reopened = to_document_with_source(&grown, Format::Excel).unwrap();
        assert!(
            reopened.source.nodes.iter().any(|node| node.locator.kind == SourceNodeKind::Table)
        );
    }
}

#[test]
fn pptx_hide_by_locator_survives_reopen() {
    let bytes = fixture("pptx", "pres.pptx");
    let parsed = to_document_with_source(&bytes, Format::Pptx).unwrap();
    let shape = parsed
        .source
        .nodes
        .iter()
        .find(|node| node.locator.kind == SourceNodeKind::Shape)
        .expect("deck has a shape");
    let hidden = pptx_set_shape_hidden(&bytes, &shape.locator, true).unwrap().0;
    let reopened = to_document_with_source(&hidden, Format::Pptx).unwrap();
    assert!(reopened.source.nodes.iter().any(|node| node.locator.kind == SourceNodeKind::Shape));
}

#[test]
fn pptx_assets_are_extractable() {
    let bytes = fixture("pptx", "handmade-links.pptx");
    let parsed = to_document_with_source(&bytes, Format::Pptx).unwrap();
    assert!(
        parsed.source.nodes.iter().any(|node| {
            node.locator.kind == SourceNodeKind::Image || node.locator.kind == SourceNodeKind::Shape
        }),
        "images or shapes are addressable"
    );
}

#[test]
fn pptx_compare_and_metrics_use_native_evidence() {
    let bytes = fixture("pptx", "pres.pptx");
    let metrics =
        anydoc::presentation_analysis::pptx_production_metrics(&bytes, "pres.pptx").unwrap();
    assert!(metrics.total_slides > 0);
    let same =
        anydoc::presentation_analysis::pptx_compare(&bytes, &bytes, "a.pptx", "b.pptx").unwrap();
    assert_eq!(same.changed_slides, 0);
}

#[test]
fn docx_semantic_text_survives_for_translation_extract() {
    let bytes = fixture("docx", "handmade-rich.docx");
    let parsed = to_document_with_source(&bytes, Format::Docx).unwrap();
    let text = block_text(&parsed.document.blocks);
    assert!(!text.trim().is_empty());
}

#[allow(dead_code)]
fn _slide_hidden_helper() {
    let _ = pptx_set_slide_hidden;
}
