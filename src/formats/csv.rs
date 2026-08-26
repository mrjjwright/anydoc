//! CSV and friends (semicolon, tab, pipe delimited).
//!
//! Field content is preserved as written (RFC 4180: spaces are part of the
//! field); only control characters are cleaned. Encoding is detected from
//! the BOM (UTF-8, UTF-16LE/BE), then UTF-8, then Windows-1252. The
//! delimiter is chosen by trial-parsing candidates and scoring record
//! consistency, so delimiters inside quoted fields don't skew the choice. The
//! format marks no header row, so the shape of the data decides whether the
//! first record is one.

use crate::error::ConvertError;
use crate::model::{
    Block, Cell, Document, DocumentWithSource, Inline, SourceLocator, SourceMap, SourceMetadata,
    SourceNode, SourceNodeKind, SpreadsheetCellSource, SpreadsheetValueType, Table, TableKind,
};
use crate::shared::header::resolve_header_rows;
use crate::shared::text::clean_text;
use csv::ReaderBuilder;
use std::borrow::Cow;

pub fn parse(bytes: &[u8]) -> Result<Document, ConvertError> {
    Ok(parse_inner(bytes, Evidence::Skip)?.document)
}

/// Convert CSV directly to Markdown without retaining 2 complete
/// 10-million-cell tables: the canonical cell model and then the rendered
/// cell grid. The first pass establishes the width and header decision; the
/// second writes rows straight into the final string.
pub fn to_markdown(bytes: &[u8]) -> Result<String, ConvertError> {
    let text = decode(bytes);
    let delimiter = sniff_delimiter(&text);
    let mut reader = ReaderBuilder::new()
        .has_headers(false)
        .flexible(true)
        .delimiter(delimiter)
        .from_reader(text.as_bytes());
    let mut record = csv::StringRecord::new();
    let mut sample: Vec<Vec<Cell>> = Vec::new();
    let mut width = 0usize;
    loop {
        match reader.read_record(&mut record) {
            Ok(false) => break,
            Ok(true) => {}
            Err(error) => {
                log::warn!("skipping unreadable csv record: {error}");
                continue;
            }
        }
        width = width.max(
            record
                .iter()
                .enumerate()
                .filter(|(_, field)| field_has_renderable_text(field))
                .map(|(index, _)| index)
                .last()
                .map_or(0, |index| index + 1),
        );
        if sample.len() <= 50 {
            sample.push(
                record
                    .iter()
                    .map(|field| Cell::from_inlines(vec![Inline::plain(clean_text(field))]))
                    .collect(),
            );
        }
    }
    if width == 0 {
        return Ok(String::new());
    }
    let header_rows = resolve_header_rows(&Table::from_rows(sample, 0, TableKind::Data), 0);
    let mut reader = ReaderBuilder::new()
        .has_headers(false)
        .flexible(true)
        .delimiter(delimiter)
        .from_reader(text.as_bytes());
    let mut out = String::with_capacity(text.len().saturating_add(text.len() / 4));
    let mut row_index = 0usize;
    if header_rows == 0 {
        push_markdown_row(&mut out, std::iter::empty(), width);
        out.push('\n');
        push_markdown_separator(&mut out, width);
        out.push('\n');
    }
    loop {
        match reader.read_record(&mut record) {
            Ok(false) => break,
            Ok(true) => {}
            Err(error) => {
                log::warn!("skipping unreadable csv record: {error}");
                continue;
            }
        }
        if row_index == 1 && header_rows == 1 {
            push_markdown_separator(&mut out, width);
            out.push('\n');
        }
        push_markdown_row(&mut out, record.iter(), width);
        out.push('\n');
        row_index += 1;
    }
    if row_index == 1 && header_rows == 1 {
        push_markdown_separator(&mut out, width);
        out.push('\n');
    }
    Ok(out)
}

/// Whether cleaning can leave non-padding content, without allocating the
/// cleaned value during the CSV width pass.
fn field_has_renderable_text(field: &str) -> bool {
    field.chars().any(|character| match character {
        '\u{ad}' | '\u{200b}' | '\u{feff}' => false,
        character if character.is_control() => false,
        character => !character.is_whitespace(),
    })
}

fn push_markdown_row<'a>(
    out: &mut String,
    fields: impl IntoIterator<Item = &'a str>,
    width: usize,
) {
    out.push('|');
    let mut written = 0usize;
    for field in fields.into_iter().take(width) {
        out.push(' ');
        if field.bytes().all(|byte| byte.is_ascii_alphanumeric()) {
            // The common export value needs neither Unicode cleaning nor
            // Markdown escaping. Append it directly instead of allocating 2
            // temporary strings for every cell in a wide CSV.
            out.push_str(field);
        } else {
            out.push_str(&crate::render::markdown::render_plain_table_cell(&clean_text(field)));
        }
        out.push_str(" |");
        written += 1;
    }
    for _ in written..width {
        out.push_str("  |");
    }
}

fn push_markdown_separator(out: &mut String, width: usize) {
    out.push('|');
    for _ in 0..width {
        out.push_str(" --- |");
    }
}

/// Parse CSV and retain row-and-column cell evidence without workbook-only claims.
pub fn parse_with_source(bytes: &[u8]) -> Result<DocumentWithSource, ConvertError> {
    parse_inner(bytes, Evidence::Collect)
}

/// Whether a parse builds the per-cell source map. A plain conversion throws
/// that map away, so it never pays for it: a CSV is nothing but cells, and
/// the evidence node of one cell costs more than the cell itself.
#[derive(PartialEq)]
enum Evidence {
    Collect,
    Skip,
}

fn parse_inner(bytes: &[u8], evidence: Evidence) -> Result<DocumentWithSource, ConvertError> {
    let text = decode(bytes);
    let delimiter = sniff_delimiter(&text);

    let mut reader = ReaderBuilder::new()
        .has_headers(false)
        .flexible(true)
        .delimiter(delimiter)
        .from_reader(text.as_bytes());

    let collect = evidence == Evidence::Collect;
    let mut rows: Vec<Vec<Cell>> = Vec::new();
    let mut source = SourceMap::default();
    if collect {
        source.nodes.push(SourceNode {
            locator: SourceLocator {
                format: "csv".into(),
                part: "csv".into(),
                kind: SourceNodeKind::Workbook,
                native_id: None,
                native_name: None,
                path: vec![],
            },
            text: None,
            metadata: Some(SourceMetadata::Workbook {
                format: "csv".into(),
                capabilities: Vec::new(),
            }),
        });
    }
    // One record buffer for the whole file, and one address buffer for the
    // whole file: neither reallocates after the first wide row.
    let mut record = csv::StringRecord::new();
    let mut address = String::new();
    let mut row_index: u32 = 0;
    loop {
        match reader.read_record(&mut record) {
            Ok(false) => break,
            Ok(true) => {}
            Err(e) => {
                // The skipped record still consumes its row coordinate, so
                // the rows after it keep the addresses they had.
                log::warn!("skipping unreadable csv record: {e}");
                row_index += 1;
                continue;
            }
        }
        let mut cells: Vec<Cell> = Vec::with_capacity(record.len());
        for (column_index, field) in record.iter().enumerate() {
            if collect {
                write_csv_address(&mut address, row_index, column_index as u32);
                let value = field.to_string();
                source.nodes.push(SourceNode {
                    locator: SourceLocator {
                        format: "csv".into(),
                        part: "csv".into(),
                        kind: SourceNodeKind::Cell,
                        native_id: Some(address.clone()),
                        native_name: None,
                        path: vec![row_index, column_index as u32],
                    },
                    text: Some(value.clone()),
                    metadata: Some(SourceMetadata::Cell(Box::new(SpreadsheetCellSource {
                        address: address.clone(),
                        raw_value: value.clone(),
                        displayed_value: value,
                        value_type: SpreadsheetValueType::String,
                        formula: None,
                        cached_value: None,
                        style_index: None,
                        style: None,
                    }))),
                });
            }
            cells.push(Cell::from_inlines(vec![Inline::plain(clean_text(field))]));
        }
        rows.push(cells);
        row_index += 1;
    }

    let mut doc = Document::default();
    let mut table = Table::from_rows(rows, 0, TableKind::Data);
    table.header_rows = resolve_header_rows(&table, 0);
    if !table.grid.is_empty() {
        doc.blocks.push(Block::Table(table));
    }
    Ok(DocumentWithSource { document: doc, source })
}

/// Write the A1 address of `(row, column)` into `out`, reusing its buffer.
/// The letters are produced least significant first into a fixed array, so
/// no per-cell allocation and no shifting is involved.
fn write_csv_address(out: &mut String, row: u32, column: u32) {
    let mut letters = [0u8; 8];
    let mut len = 0;
    let mut number = column as u64 + 1;
    while number > 0 {
        letters[len] = b'A' + ((number - 1) % 26) as u8;
        len += 1;
        number = (number - 1) / 26;
    }
    out.clear();
    for i in (0..len).rev() {
        out.push(char::from(letters[i]));
    }
    let mut digits = [0u8; 12];
    let mut count = 0;
    let mut n = row as u64 + 1;
    while n > 0 {
        digits[count] = b'0' + (n % 10) as u8;
        count += 1;
        n /= 10;
    }
    for i in (0..count).rev() {
        out.push(char::from(digits[i]));
    }
}

fn decode(bytes: &[u8]) -> Cow<'_, str> {
    match bytes {
        [0xFF, 0xFE, ..] => {
            let (s, _, _) = encoding_rs::UTF_16LE.decode(bytes);
            Cow::Owned(s.into_owned())
        }
        [0xFE, 0xFF, ..] => {
            let (s, _, _) = encoding_rs::UTF_16BE.decode(bytes);
            Cow::Owned(s.into_owned())
        }
        _ => {
            let bytes = bytes.strip_prefix(&[0xEF, 0xBB, 0xBF]).unwrap_or(bytes);
            match std::str::from_utf8(bytes) {
                Ok(s) => Cow::Borrowed(s),
                Err(_) => {
                    let (s, _, _) = encoding_rs::WINDOWS_1252.decode(bytes);
                    Cow::Owned(s.into_owned())
                }
            }
        }
    }
}

/// Trial-parse each candidate over the leading records and score by field
/// consistency; comma wins ties.
fn sniff_delimiter(text: &str) -> u8 {
    const CANDIDATES: [u8; 4] = *b",;\t|";
    let mut best = (b',', 0u32);
    for d in CANDIDATES {
        let mut reader = ReaderBuilder::new()
            .has_headers(false)
            .flexible(true)
            .delimiter(d)
            .from_reader(text.as_bytes());
        // Sample complete records (the reader is streaming, so this reads
        // only as much input as the records span): sampling physical lines
        // would cut a quoted multiline field in half.
        let counts: Vec<usize> =
            reader.records().map_while(Result::ok).take(20).map(|r| r.len()).collect();
        if counts.is_empty() {
            continue;
        }
        // Modal field count and how dominant it is.
        let mut tally: std::collections::HashMap<usize, u32> = std::collections::HashMap::new();
        for &c in &counts {
            *tally.entry(c).or_default() += 1;
        }
        // Frequency ties break toward the wider record shape so the choice
        // never depends on hash-map iteration order.
        let (&modal, &freq) = tally.iter().max_by_key(|&(&count, &f)| (f, count)).unwrap();
        if modal < 2 {
            continue; // a delimiter that never splits carries no signal
        }
        // Consistency first, then wider records break the tie.
        let score = freq * 1000 + modal.min(500) as u32;
        if score > best.1 {
            best = (d, score);
        }
    }
    best.0
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn quoted_fields_keep_padding() {
        let doc = parse(b"a,b\n\"  padded  \",x\n").unwrap();
        let Block::Table(t) = &doc.blocks[0] else { panic!() };
        let crate::model::CellSlot::Origin(cell) = &t.grid[1][0] else { panic!() };
        let Block::Paragraph(inlines) = &cell.blocks[0] else { panic!() };
        let crate::model::Inline::Text { text, .. } = &inlines[0] else { panic!() };
        assert_eq!(text, "  padded  ");
    }

    #[test]
    fn direct_markdown_matches_the_canonical_document_renderer() {
        for bytes in [
            b"name,qty\nalpha,1\nbeta,2\n".as_slice(),
            b"alpha,1\nbeta,2\n".as_slice(),
            b"name,notes,\nalpha,\"a | b\",\nbeta,\"  padded  \",\n".as_slice(),
            b"title\na\nb\n".as_slice(),
        ] {
            assert_eq!(
                to_markdown(bytes).unwrap(),
                crate::render::markdown::document_to_markdown(&parse(bytes).unwrap())
            );
        }
    }

    #[test]
    fn quoted_delimiters_do_not_skew_sniffing() {
        // Semicolon-delimited with commas inside quoted fields.
        assert_eq!(sniff_delimiter("a;b;c\n\"1,5\";\"2,5\";x\n\"3,0\";y;z\n"), b';');
        assert_eq!(sniff_delimiter("a,b,c\n1,2,3\n"), b',');
        assert_eq!(sniff_delimiter("a\tb\n1\t2\n"), b'\t');
    }

    #[test]
    fn multiline_quoted_field_does_not_break_sniffing() {
        // A quoted field spanning more physical lines than the old 20-line
        // sample window; the record-based sample must still see semicolons.
        let long_field = format!("\"{}\"", vec!["line"; 30].join("\n"));
        let text = format!("a;b;c\n{long_field};2;3\nx;y;z\n");
        assert_eq!(sniff_delimiter(&text), b';');
    }

    #[test]
    fn addresses_match_a1_notation() {
        let mut buf = String::new();
        for (row, column, expected) in [
            (0u32, 0u32, "A1"),
            (0, 25, "Z1"),
            (0, 26, "AA1"),
            (9, 27, "AB10"),
            (99_999, 701, "ZZ100000"),
            (0, 702, "AAA1"),
        ] {
            write_csv_address(&mut buf, row, column);
            assert_eq!(buf, expected, "row {row}, column {column}");
        }
    }

    #[test]
    fn utf16_bom_decodes() {
        let mut bytes = vec![0xFF, 0xFE];
        for u in "x,y\ncafé,90\n".encode_utf16() {
            bytes.extend_from_slice(&u.to_le_bytes());
        }
        let doc = parse(&bytes).unwrap();
        assert!(!doc.blocks.is_empty());
    }

    #[test]
    fn csv_provenance_is_row_and_field_only() {
        let parsed = parse_with_source(b"name,value\nalpha,=A1\n").unwrap();
        assert!(matches!(
            parsed.source.nodes[0].metadata,
            Some(SourceMetadata::Workbook { ref format, .. }) if format == "csv"
        ));
        assert!(!parsed.source.nodes.iter().any(|node| node.locator.kind == SourceNodeKind::Sheet));
        let b2 = parsed
            .source
            .nodes
            .iter()
            .find(|node| node.locator.native_id.as_deref() == Some("B2"))
            .unwrap();
        let Some(SourceMetadata::Cell(cell)) = &b2.metadata else { panic!() };
        assert_eq!(cell.raw_value, "=A1");
        assert_eq!(cell.value_type, SpreadsheetValueType::String);
        assert_eq!(cell.formula, None, "CSV text is not promoted to a workbook formula");
        assert_eq!(cell.cached_value, None);
    }
}
