//! Temporary: native Rust cost of to_document_with_source on a generated workbook.
fn main() {
    let rows: usize = std::env::args().nth(1).unwrap().parse().unwrap();
    let cols: usize = std::env::args().nth(2).unwrap().parse().unwrap();
    use anydoc::spreadsheet::{XlsxBuildCell, XlsxBuildSheet, XlsxBuildWorkbook, XlsxValue};
    let sheet_rows = (0..rows)
        .map(|r| {
            (0..cols)
                .map(|c| XlsxBuildCell {
                    value: Some(XlsxValue::String(format!("row {r} column {c} value"))),
                    ..XlsxBuildCell::default()
                })
                .collect()
        })
        .collect();
    let bytes = anydoc::spreadsheet::xlsx_build(&XlsxBuildWorkbook {
        sheets: vec![XlsxBuildSheet {
            name: "Data".into(),
            rows: sheet_rows,
            ..Default::default()
        }],
        styles: Vec::new(),
    })
    .unwrap();
    let started = std::time::Instant::now();
    let parsed = anydoc::to_document_with_source(&bytes, Some(anydoc::Format::Excel)).unwrap();
    let elapsed = started.elapsed();
    println!(
        "native rust to_document_with_source: {:?} for {} nodes ({} bytes)",
        elapsed,
        parsed.source.nodes.len(),
        bytes.len()
    );
}
