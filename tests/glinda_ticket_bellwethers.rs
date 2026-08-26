//! Cross-repository bellwethers for 2 Glinda workflows considered for AnyDoc migration.
//!
//! These use the real, durable Glinda research files. They intentionally fail when the
//! sibling Glinda checkout or either ticket fixture is missing: losing the evidence must
//! not silently turn this into a synthetic parser test.

use anydoc::model::{
    Block, CellSlot, ProjectionOrigin, SourceMetadata, SourceNodeKind, inlines_to_plain_text,
};
use anydoc::presentation::pptx_chart_text;
use anydoc::presentation_analysis::pptx_production_metrics;
use anydoc::spreadsheet::{
    XlsxBatchCellEdit, XlsxBatchColumnWidth, XlsxCellEdit, XlsxRichTextRun, XlsxValue,
    xlsx_batch_edit, xlsx_edit_cell_at,
};
use anydoc::{Format, docx_replace_run_text, to_document_with_source};
use std::path::{Path, PathBuf};
use std::{fs::File, io::Read};
use zip::ZipArchive;

fn glinda_file(path: &str) -> PathBuf {
    // Glinda became a workspace, so desktop-owned evidence moved under apps/desktop.
    let root = Path::new(env!("CARGO_MANIFEST_DIR")).join("../glinda");
    let moved = root.join("apps/desktop").join(path);
    if moved.exists() { moved } else { root.join(path) }
}

fn read_glinda_file(path: &str) -> Vec<u8> {
    let path = glinda_file(path);
    std::fs::read(&path)
        .unwrap_or_else(|error| panic!("missing bellwether {}: {error}", path.display()))
}

fn read_ticket_zip_file(zip_path: &Path, suffix: &str) -> Vec<u8> {
    let file = File::open(zip_path)
        .unwrap_or_else(|error| panic!("missing ticket bundle {}: {error}", zip_path.display()));
    let mut archive = ZipArchive::new(file).expect("ticket bundle must be a ZIP file");
    let index = (0..archive.len())
        .find(|index| archive.by_index(*index).unwrap().name().ends_with(suffix))
        .unwrap_or_else(|| panic!("ticket bundle must contain {suffix}"));
    let mut entry = archive.by_index(index).unwrap();
    let mut bytes = Vec::new();
    entry.read_to_end(&mut bytes).unwrap();
    bytes
}

fn blocks_text(blocks: &[Block]) -> String {
    let mut text = String::new();
    for block in blocks {
        match block {
            Block::Paragraph(inlines) => text.push_str(&inlines_to_plain_text(inlines)),
            Block::Heading { content, .. } => text.push_str(&inlines_to_plain_text(content)),
            Block::BlockQuote(children) => text.push_str(&blocks_text(children)),
            Block::CodeBlock { text: code, .. } => text.push_str(code),
            Block::Math(math) => text.push_str(math),
            Block::List(list) => {
                for item in &list.items {
                    text.push_str(&blocks_text(&item.blocks));
                }
            }
            Block::Table(table) => {
                for row in &table.grid {
                    for slot in row {
                        if let CellSlot::Origin(cell) = slot {
                            text.push_str(&blocks_text(&cell.blocks));
                        }
                    }
                }
            }
            Block::Rule => {}
        }
    }
    text
}

/// The real MQM batch write: 5 worksheets of the production template, 217 rows each, nine
/// styled columns, plus every column width, applied in one call. The Evaluation worksheet
/// alone is over a megabyte of XML, so this fails loudly if the batch writer ever goes back
/// to re-serialising a sheet per cell.
#[test]
fn rt_1092478_mqm_real_template_batch_write_stays_in_milliseconds() {
    const ROWS: u32 = 217;
    const COLUMNS: u32 = 9;
    let bytes = read_glinda_file("extraResources/examples/caiMqmLqcEvaluation_template.xlsx");
    let parsed = to_document_with_source(&bytes, Format::Excel).unwrap();
    let sheets: Vec<_> = parsed
        .source
        .nodes
        .iter()
        .filter(|node| node.locator.kind == SourceNodeKind::Sheet)
        .take(5)
        .map(|node| node.locator.clone())
        .collect();
    assert_eq!(sheets.len(), 5);

    let mut cell_edits = Vec::new();
    let mut column_widths = Vec::new();
    for sheet in &sheets {
        for column in 1..=COLUMNS {
            column_widths.push(XlsxBatchColumnWidth {
                sheet: sheet.clone(),
                column,
                width: 12.0 + f64::from(column),
            });
        }
        for row in 2..=(ROWS + 1) {
            for column in 1..=COLUMNS {
                cell_edits.push(XlsxBatchCellEdit {
                    sheet: sheet.clone(),
                    address: format!("{}{row}", column_letter(column)),
                    edit: XlsxCellEdit::SetValue(XlsxValue::String(format!(
                        "MQM finding {row}/{column} with enough prose to look like real segment text"
                    ))),
                    fill_color: if column == 1 { Some("FFEEEEEE".into()) } else { None },
                    wrap_text: column > 1,
                });
            }
        }
    }
    assert_eq!(cell_edits.len(), 5 * ROWS as usize * COLUMNS as usize);

    let started = std::time::Instant::now();
    let (output, ledger) = xlsx_batch_edit(&bytes, &cell_edits, &column_widths).unwrap();
    let elapsed = started.elapsed();
    println!(
        "real MQM template batch: {} cells and {} widths across {} sheets in {:?}",
        cell_edits.len(),
        column_widths.len(),
        sheets.len(),
        elapsed
    );

    // Five worksheets plus styles change; every other part keeps its stored bytes.
    assert_eq!(ledger.entries.iter().filter(|entry| !entry.byte_identical).count(), 6);
    assert!(
        ledger
            .entries
            .iter()
            .any(|entry| { entry.part == "xl/media/image1.png" && entry.byte_identical })
    );

    let reopened = to_document_with_source(&output, Format::Excel).unwrap();
    let written = reopened
        .source
        .nodes
        .iter()
        .filter(|node| node.text.as_deref().is_some_and(|text| text.starts_with("MQM finding ")))
        .count();
    assert_eq!(written, cell_edits.len());
    assert!(
        elapsed < std::time::Duration::from_millis(300),
        "real MQM batch write took {elapsed:?}, which is not milliseconds"
    );
}

fn column_letter(mut column: u32) -> String {
    let mut name = String::new();
    while column > 0 {
        name.insert(0, (b'A' + ((column - 1) % 26) as u8) as char);
        column = (column - 1) / 26;
    }
    name
}

#[test]
fn rt_1092478_mqm_icx_template_keeps_its_six_sheet_contract_after_an_addressed_write() {
    let bytes = read_glinda_file("extraResources/examples/caiMqmLqcEvaluation_template.xlsx");
    let parsed = to_document_with_source(&bytes, Format::Excel).unwrap();

    let sheet_names: Vec<_> = parsed
        .source
        .nodes
        .iter()
        .filter_map(|node| match &node.metadata {
            Some(SourceMetadata::Sheet { name, .. }) => Some(name.as_str()),
            _ => None,
        })
        .collect();
    assert_eq!(
        sheet_names,
        [
            "Evaluation",
            "Instructions",
            "Definition - Categories",
            "Definition - Rating",
            "Definition - Severity",
            "Validation_values",
        ]
    );

    let evaluation_sheet = parsed
        .source
        .nodes
        .iter()
        .find(|node| {
            matches!(
                &node.metadata,
                Some(SourceMetadata::Sheet { name, .. }) if name == "Evaluation"
            )
        })
        .expect("Evaluation sheet must remain addressable");

    let (changed, ledger) = xlsx_edit_cell_at(
        &bytes,
        &evaluation_sheet.locator,
        "A2",
        XlsxCellEdit::SetValue(XlsxValue::String("bellwether.html".into())),
    )
    .unwrap();
    assert!(ledger.entries.iter().any(|entry| !entry.byte_identical));
    assert!(
        ledger
            .entries
            .iter()
            .filter(|entry| !entry.byte_identical)
            .all(|entry| { entry.part == evaluation_sheet.locator.part })
    );

    let reopened = to_document_with_source(&changed, Format::Excel).unwrap();
    let reopened_sheet_names: Vec<_> = reopened
        .source
        .nodes
        .iter()
        .filter_map(|node| match &node.metadata {
            Some(SourceMetadata::Sheet { name, .. }) => Some(name.as_str()),
            _ => None,
        })
        .collect();
    assert_eq!(reopened_sheet_names, sheet_names);
    let reopened_a2 = reopened
        .source
        .nodes
        .iter()
        .find(|node| {
            node.locator.part == evaluation_sheet.locator.part
                && node.locator.native_id.as_deref() == Some("A2")
        })
        .expect("written Evaluation!A2 must reopen");
    match &reopened_a2.metadata {
        Some(SourceMetadata::Cell(cell)) => {
            assert_eq!(cell.raw_value, "bellwether.html");
            assert_eq!(
                cell.style_index,
                Some(7),
                "new MQM cells inherit the template column style"
            );
        }
        _ => panic!("written Evaluation!A2 must retain typed cell evidence"),
    }
}

#[test]
fn rt_1094224_ib_preflight_real_deck_matches_the_production_contract() {
    let bytes = read_glinda_file("research/content_presentation_ibPreflight_example.pptx");
    let metrics =
        pptx_production_metrics(&bytes, "content_presentation_ibPreflight_example.pptx").unwrap();

    assert_eq!(metrics.total_slides, 26);
    assert_eq!(metrics.hidden_slides, 2);
    assert_eq!(metrics.image_count, 53);
    assert_eq!(metrics.chart_count, 1);
    assert_eq!(metrics.table_count, 1);
    assert_eq!(metrics.video_count, 2);
    assert_eq!(metrics.slide_width_emu, 12_192_000);
    assert_eq!(metrics.slide_height_emu, 6_858_000);
    assert_eq!(metrics.slides.iter().filter(|slide| slide.image_count > 0).count(), 23);
    let chart_values: Vec<_> =
        pptx_chart_text(&bytes).unwrap().into_iter().map(|item| item.value).collect();
    for expected in [
        "Revenue by Region",
        "Revenue (USD millions)",
        "North America",
        "Q1 2024",
        "Q2 2024",
        "Q3 2024",
        "Q4 2024",
        "Europe",
    ] {
        assert!(
            chart_values.iter().any(|value| value == expected),
            "missing chart string: {expected}"
        );
    }

    let parsed = to_document_with_source(&bytes, Format::Pptx).unwrap();
    let shapes: Vec<_> = parsed
        .source
        .nodes
        .iter()
        .filter(|node| node.locator.kind == SourceNodeKind::Shape)
        .collect();
    assert!(!shapes.is_empty());
    assert!(shapes.iter().any(|node| {
        matches!(
            &node.metadata,
            Some(SourceMetadata::PptxShape(shape))
                if shape.transform.is_some() && shape.preset_geometry.is_some()
        )
    }));
    assert!(parsed.source.nodes.iter().any(|node| node.locator.kind == SourceNodeKind::Image));
    assert!(parsed.source.nodes.iter().any(|node| node.locator.kind == SourceNodeKind::Notes));
}

#[test]
fn rt_1154313_tricolumn_real_844_segment_document_keeps_its_four_column_contract() {
    let zip_path = Path::new(env!("HOME"))
        .join("Downloads/rt/ticket-1154313-tricolumn-bellwether/23808249-BN.zip");
    let bytes = read_ticket_zip_file(&zip_path, ".docx");
    let parsed = to_document_with_source(&bytes, Format::Docx).unwrap();

    let table = parsed
        .document
        .blocks
        .iter()
        .find_map(|block| match block {
            Block::Table(table) => Some(table),
            _ => None,
        })
        .expect("the ticket document must contain its tricolumn table");
    assert_eq!(table.grid.len(), 845, "one header plus all 844 ticket segments");
    assert!(table.grid.iter().all(|row| row.len() == 4));

    let headers: Vec<_> = table.grid[0]
        .iter()
        .map(|slot| match slot {
            CellSlot::Origin(cell) => blocks_text(&cell.blocks),
            CellSlot::Covered { .. } => panic!("headers must not be merged"),
        })
        .collect();
    assert_eq!(headers, ["ID", "Source (en-us)", "Target (bn-in)", "Target (en)"]);
    let non_empty_by_column: Vec<_> = (0..4)
        .map(|column| {
            table.grid[1..]
                .iter()
                .filter(|row| match &row[column] {
                    CellSlot::Origin(cell) => !blocks_text(&cell.blocks).trim().is_empty(),
                    CellSlot::Covered { .. } => false,
                })
                .count()
        })
        .collect();
    assert_eq!(non_empty_by_column, [844, 844, 844, 844]);

    let cells = parsed
        .source
        .nodes
        .iter()
        .filter(|node| node.locator.kind == SourceNodeKind::TableCell)
        .count();
    assert_eq!(cells, 845 * 4, "every workflow cell must remain addressable");
    assert!(parsed.source.projections.iter().any(|projection| {
        matches!(projection.origin, ProjectionOrigin::Direct { .. })
            && projection.target.end > projection.target.start
    }));
}

#[test]
fn rt_1094216_samsung_real_fixture_preserves_the_sheet_and_exact_tag_writes() {
    let bytes = read_glinda_file("research/samsung-survey-rt1094216/small_survey_data.xlsx");
    let parsed = to_document_with_source(&bytes, Format::Excel).unwrap();
    let sheet = parsed
        .source
        .nodes
        .iter()
        .find(|node| {
            matches!(&node.metadata, Some(SourceMetadata::Sheet { name, .. }) if name == "Data_Test")
        })
        .expect("Data_Test sheet must remain addressable");

    let (row_three, _) = xlsx_edit_cell_at(
        &bytes,
        &sheet.locator,
        "AJ3",
        XlsxCellEdit::SetValue(XlsxValue::String(
            "(other) Price, (other) Promo, Long-Lasting Battery Life".into(),
        )),
    )
    .unwrap();
    let reparsed = to_document_with_source(&row_three, Format::Excel).unwrap();
    let reparsed_sheet = reparsed
        .source
        .nodes
        .iter()
        .find(|node| {
            matches!(&node.metadata, Some(SourceMetadata::Sheet { name, .. }) if name == "Data_Test")
        })
        .unwrap();
    let (changed, _) = xlsx_edit_cell_at(
        &row_three,
        &reparsed_sheet.locator,
        "AJ4",
        XlsxCellEdit::SetValue(XlsxValue::String("(other) Price".into())),
    )
    .unwrap();

    let reopened = to_document_with_source(&changed, Format::Excel).unwrap();
    let values = |address: &str| {
        reopened.source.nodes.iter().find_map(|node| {
            if node.locator.native_id.as_deref() == Some(address) {
                match &node.metadata {
                    Some(SourceMetadata::Cell(cell)) => Some(cell.raw_value.as_str()),
                    _ => None,
                }
            } else {
                None
            }
        })
    };
    assert_eq!(values("AJ3"), Some("(other) Price, (other) Promo, Long-Lasting Battery Life"));
    assert_eq!(values("AJ4"), Some("(other) Price"));
    assert!(values("A3").is_some(), "source survey rows must survive tag writes");
}

#[test]
fn rt_1091453_dft_preflight_source_and_recon_template_keep_their_native_contracts() {
    let source = read_glinda_file(
        "research/com_transperfect/lifeSciences/dftPreflightSuppliedGlindaTest1/1-Source Prep/e-PD prep/KSQ _US-eng_01MAY2019_F.docx",
    );
    let parsed_source = to_document_with_source(&source, Format::Docx).unwrap();
    let text = blocks_text(&parsed_source.document.blocks);
    assert!(text.contains("King’s Sarcoidosis Questionnaire"));
    assert!(text.contains("‘air hunger’"));
    for question in 1..=29 {
        assert!(text.contains(&question.to_string()), "missing questionnaire item {question}");
    }
    assert!(
        parsed_source
            .source
            .nodes
            .iter()
            .filter(|node| node.locator.kind == SourceNodeKind::TableCell)
            .count()
            > 200
    );

    let workbook = read_glinda_file(
        "research/com_transperfect/lifeSciences/dftPreflightSuppliedGlindaTest1/2-DFT/b-Recon/File Name_Recon Report.xlsx",
    );
    let parsed_workbook = to_document_with_source(&workbook, Format::Excel).unwrap();
    let sheet = parsed_workbook
        .source
        .nodes
        .iter()
        .find(|node| {
            matches!(&node.metadata, Some(SourceMetadata::Sheet { name, .. }) if name == "Sheet1")
        })
        .expect("the Recon report sheet must remain addressable");
    let (changed, ledger) = xlsx_edit_cell_at(
        &workbook,
        &sheet.locator,
        "A4",
        XlsxCellEdit::SetValue(XlsxValue::RichText(vec![
            XlsxRichTextRun { text: "[g1]".into(), font_color: Some("FFFF0000".into()) },
            XlsxRichTextRun { text: "King’s Sarcoidosis Questionnaire".into(), font_color: None },
            XlsxRichTextRun { text: "[/g1]".into(), font_color: Some("FFFF0000".into()) },
        ])),
    )
    .unwrap();
    assert!(ledger.entries.iter().any(|entry| !entry.byte_identical));
    let reopened = to_document_with_source(&changed, Format::Excel).unwrap();
    assert!(reopened.source.nodes.iter().any(|node| {
        node.locator.native_id.as_deref() == Some("A4")
            && matches!(&node.metadata, Some(SourceMetadata::Cell(cell)) if cell.raw_value == "[g1]King’s Sarcoidosis Questionnaire[/g1]")
    }));
    let mut archive = ZipArchive::new(std::io::Cursor::new(&changed)).unwrap();
    let mut sheet_xml = String::new();
    archive.by_name(&sheet.locator.part).unwrap().read_to_string(&mut sheet_xml).unwrap();
    assert!(sheet_xml.contains(r#"<color rgb="FFFF0000"/>"#));
}

#[test]
fn dior_guideline_real_document_keeps_its_eleven_sections_and_addressed_edit() {
    let bytes = read_glinda_file("research/com_transperfect/dior/guidelines/Dior_Men_FR_Bags.docx");
    let parsed = to_document_with_source(&bytes, Format::Docx).unwrap();
    let headings: Vec<_> = parsed
        .document
        .blocks
        .iter()
        .filter_map(|block| match block {
            Block::Heading { level: 1, content, .. } => Some(inlines_to_plain_text(content)),
            _ => None,
        })
        .collect();
    assert_eq!(headings.len(), 12, "document title plus the 11 workflow sections");
    assert_eq!(headings[0], "Men Bags");
    for expected in
        ["Titre et Sous-titre", "Description", "Caractéristiques", "SIZE and FIT", "Terminologie"]
    {
        assert!(headings.iter().any(|heading| heading == expected));
    }

    let run = parsed
        .source
        .nodes
        .iter()
        .find(|node| {
            node.locator.kind == SourceNodeKind::Run
                && node.text.as_deref() == Some("Table des matières")
        })
        .expect("the parity workflow text run must remain addressable");
    let changed =
        docx_replace_run_text(&bytes, &run.locator, "Parity: this paragraph was replaced").unwrap();
    let reopened = to_document_with_source(&changed, Format::Docx).unwrap();
    assert!(blocks_text(&reopened.document.blocks).contains("Parity: this paragraph was replaced"));
    assert!(
        reopened
            .source
            .nodes
            .iter()
            .filter(|node| node.locator.kind == SourceNodeKind::Paragraph)
            .count()
            > 150
    );
}
