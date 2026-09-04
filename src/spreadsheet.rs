//! Lossless XLSX cell editing through reader-produced source locators.

use crate::error::ConvertError;
use crate::model::{SourceLocator, SourceNodeKind, SpreadsheetSheetVisibility};
use quick_xml::events::{BytesEnd, BytesStart, BytesText, Event};
use quick_xml::{Reader, Writer};
use std::borrow::Cow;
use std::collections::BTreeMap;
use std::io::{Cursor, Read, Write};

/// Mutations supported by the XLSX writer.
#[derive(Debug, Clone, PartialEq)]
pub enum XlsxCellEdit {
    /// Set a scalar cell value.
    SetValue(XlsxValue),
    /// Set a formula and remove its stale cached result.
    SetFormula(String),
    /// Clear value and formula while retaining cell style and address.
    Clear,
    /// What-if data table formula on the top-left cell of `range`.
    SetDataTable {
        /// Result range, A1.
        range: String,
        /// Row-input cell, A1. Empty when the table is column-only.
        row_input: String,
        /// Column-input cell, A1. Empty when the table is row-only.
        column_input: String,
    },
}

/// Scalar values accepted by [`XlsxCellEdit::SetValue`].
#[derive(Debug, Clone, PartialEq)]
pub enum XlsxValue {
    /// String value.
    String(String),
    /// Numeric value written without locale formatting.
    Number(f64),
    /// Boolean value.
    Boolean(bool),
    /// Inline rich text with optional font colour on each run.
    RichText(Vec<XlsxRichTextRun>),
}

/// One inline rich-text run in an XLSX cell.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct XlsxRichTextRun {
    /// Run text.
    pub text: String,
    /// Optional 8-digit ARGB font colour.
    pub font_color: Option<String>,
}

/// One cell in a batch write. Repeating an address keeps the last edit for it.
#[derive(Debug, Clone, PartialEq)]
pub struct XlsxBatchCellEdit {
    /// Reader-produced worksheet locator.
    pub sheet: SourceLocator,
    /// Cell address such as `C12`.
    pub address: String,
    /// Mutation to apply.
    pub edit: XlsxCellEdit,
    /// Optional 8-digit ARGB solid fill.
    pub fill_color: Option<String>,
    /// Wrap the cell text.
    pub wrap_text: bool,
}

/// One column width in a batch write.
#[derive(Debug, Clone, PartialEq)]
pub struct XlsxBatchColumnWidth {
    /// Reader-produced worksheet locator.
    pub sheet: SourceLocator,
    /// One-based column number.
    pub column: u32,
    /// Width in Excel character units.
    pub width: f64,
}

/// Apply many cell and width edits while opening and writing the XLSX package once.
///
/// Every worksheet is re-serialised exactly once, however many cells it receives, so cost
/// is linear in package size plus edit count rather than in cells multiplied by sheet size.
pub fn xlsx_batch_edit(
    bytes: &[u8],
    cell_edits: &[XlsxBatchCellEdit],
    column_widths: &[XlsxBatchColumnWidth],
) -> Result<(Vec<u8>, PreservationLedger), ConvertError> {
    let mut plans: BTreeMap<String, SheetBatchPlan> = BTreeMap::new();
    let mut style_slots: BTreeMap<(Option<String>, bool), u32> = BTreeMap::new();
    for item in cell_edits {
        batch_sheet_part(&item.sheet, "batch cell editing")?;
        let (row, column) = parse_address(&item.address)?;
        let style_key = (item.fill_color.is_some() || item.wrap_text)
            .then(|| (item.fill_color.clone(), item.wrap_text));
        if let Some(key) = &style_key {
            style_slots.insert(key.clone(), 0);
        }
        plans.entry(item.sheet.part.clone()).or_default().cells.push(PreparedBatchCellEdit {
            address: item.address.clone(),
            row,
            column,
            edit: item.edit.clone(),
            style_key,
            style_index: None,
        });
    }
    for item in column_widths {
        batch_sheet_part(&item.sheet, "batch column widths")?;
        if item.column == 0 || item.column > 16_384 || !item.width.is_finite() || item.width <= 0.0
        {
            return Err(ConvertError::malformed("invalid XLSX column width"));
        }
        plans.entry(item.sheet.part.clone()).or_default().widths.insert(item.column, item.width);
    }

    let mut wanted: Vec<String> = plans.keys().cloned().collect();
    if !style_slots.is_empty() {
        wanted.push("xl/styles.xml".into());
    }
    let ArchiveSelection { names: part_names, mut parts } = archive_selected_parts(bytes, &wanted)?;

    let mut changed: BTreeMap<String, Vec<u8>> = BTreeMap::new();
    if !style_slots.is_empty() {
        let mut styles = parts
            .remove("xl/styles.xml")
            .ok_or_else(|| ConvertError::MissingPart { part: "xl/styles.xml".into() })?;
        for (key, slot) in &mut style_slots {
            let (next, index) = append_cell_style(&styles, key.0.as_deref(), key.1)?;
            styles = next;
            *slot = index;
        }
        changed.insert("xl/styles.xml".into(), styles);
    }
    for (part, plan) in &mut plans {
        for cell in &mut plan.cells {
            cell.style_index = cell.style_key.as_ref().map(|key| style_slots[key]);
        }
        plan.cells.sort_by_key(|item| (item.row, item.column));
        // A repeated address keeps its last edit, matching one-call-per-cell editing.
        plan.cells.reverse();
        plan.cells.dedup_by(|left, right| left.row == right.row && left.column == right.column);
        plan.cells.reverse();
        let sheet =
            parts.get(part).ok_or_else(|| ConvertError::MissingPart { part: part.clone() })?;
        changed.insert(part.clone(), rewrite_sheet_batch(sheet, &plan.cells, &plan.widths)?);
    }
    let output = replace_archive_parts_raw(bytes, &changed)?;
    let entries = part_names
        .into_iter()
        .map(|part| PreservationEntry {
            byte_identical: !changed.contains_key(&part),
            reason: if changed.contains_key(&part) {
                "batch spreadsheet edit".into()
            } else {
                String::new()
            },
            part,
        })
        .collect();
    Ok((output, PreservationLedger { entries }))
}

fn batch_sheet_part(sheet: &SourceLocator, operation: &str) -> Result<(), ConvertError> {
    if sheet.format != "xlsx"
        || sheet.kind != SourceNodeKind::Sheet
        || !sheet.part.starts_with("xl/worksheets/")
    {
        return Err(ConvertError::Unsupported(format!(
            "{operation} requires reader-produced XLSX sheet locators"
        )));
    }
    Ok(())
}

#[derive(Debug, Clone, Default)]
struct SheetBatchPlan {
    cells: Vec<PreparedBatchCellEdit>,
    widths: BTreeMap<u32, f64>,
}

#[derive(Debug, Clone)]
struct PreparedBatchCellEdit {
    address: String,
    row: u32,
    column: u32,
    edit: XlsxCellEdit,
    style_key: Option<(Option<String>, bool)>,
    style_index: Option<u32>,
}

/// Style index a newly created cell inherits from its worksheet column.
pub(crate) fn column_style(columns: &[(u32, u32, String)], column: u32) -> Option<&str> {
    columns
        .iter()
        .find(|(min, max, _)| *min <= column && column <= *max)
        .map(|(_, _, style)| style.as_str())
}

fn write_prepared_cell(
    writer: &mut Writer<Vec<u8>>,
    original: Option<&BytesStart<'_>>,
    item: &PreparedBatchCellEdit,
    columns: &[(u32, u32, String)],
) -> Result<(), ConvertError> {
    match (original, item.style_index) {
        // The worksheet already holds this cell and the edit keeps whatever style it had.
        (Some(start), None) => write_cell(writer, start, &item.address, &item.edit),
        (Some(start), Some(style_index)) => write_cell(
            writer,
            &rewrite_reference_attr(start, b"s", &style_index.to_string()),
            &item.address,
            &item.edit,
        ),
        // A new cell takes the requested style, else the one its column supplies.
        (None, style_index) => {
            let mut start = BytesStart::new("c");
            start.push_attribute(("r", item.address.as_str()));
            let style = style_index
                .map(|index| index.to_string())
                .or_else(|| column_style(columns, item.column).map(str::to_string));
            if let Some(style) = style {
                start.push_attribute(("s", style.as_str()));
            }
            write_cell(writer, &start, &item.address, &item.edit)
        }
    }
}

/// Write whole rows that the worksheet does not contain yet, stopping before `before_row`.
fn write_prepared_rows(
    writer: &mut Writer<Vec<u8>>,
    edits: &[PreparedBatchCellEdit],
    cursor: &mut usize,
    before_row: Option<u32>,
    columns: &[(u32, u32, String)],
) -> Result<(), ConvertError> {
    while *cursor < edits.len() && before_row.is_none_or(|row| edits[*cursor].row < row) {
        let row = edits[*cursor].row;
        let mut start = BytesStart::new("row");
        let row_text = row.to_string();
        start.push_attribute(("r", row_text.as_str()));
        writer.write_event(Event::Start(start))?;
        write_prepared_cells_in_row(writer, edits, cursor, row, columns)?;
        writer.write_event(Event::End(BytesEnd::new("row")))?;
    }
    Ok(())
}

fn write_prepared_cells_in_row(
    writer: &mut Writer<Vec<u8>>,
    edits: &[PreparedBatchCellEdit],
    cursor: &mut usize,
    row: u32,
    columns: &[(u32, u32, String)],
) -> Result<(), ConvertError> {
    while *cursor < edits.len() && edits[*cursor].row == row {
        write_prepared_cell(writer, None, &edits[*cursor], columns)?;
        *cursor += 1;
    }
    Ok(())
}

/// Rewrite one worksheet, applying every cell edit and column width in a single pass.
fn rewrite_sheet_batch(
    xml: &[u8],
    edits: &[PreparedBatchCellEdit],
    widths: &BTreeMap<u32, f64>,
) -> Result<Vec<u8>, ConvertError> {
    let mut reader = Reader::from_reader(xml);
    reader.config_mut().trim_text(false);
    let mut writer = Writer::new(Vec::with_capacity(xml.len() + edits.len() * 96));
    let mut cursor = 0usize;
    let mut in_sheet_data = false;
    let mut in_cols = false;
    let mut has_cols = false;
    let mut current_row = None;
    // Worksheet columns precede sheetData, so inherited styles are known before any cell.
    let mut columns: Vec<(u32, u32, String)> = Vec::new();
    let mut written_widths: BTreeMap<u32, ()> = BTreeMap::new();
    loop {
        match reader.read_event().map_err(xml_error)? {
            Event::Start(start) if start.name().as_ref() == b"cols" => {
                has_cols = true;
                in_cols = true;
                writer.write_event(Event::Start(start))?;
            }
            Event::Empty(start) if start.name().as_ref() == b"cols" && !widths.is_empty() => {
                has_cols = true;
                writer.write_event(Event::Start(start))?;
                write_remaining_columns(&mut writer, widths, &mut written_widths)?;
                writer.write_event(Event::End(BytesEnd::new("cols")))?;
            }
            Event::Start(start) if in_cols && start.name().as_ref() == b"col" => {
                record_column_style(&start, &mut columns);
                writer.write_event(Event::Start(start))?;
            }
            Event::Empty(start) if in_cols && start.name().as_ref() == b"col" => {
                record_column_style(&start, &mut columns);
                let single =
                    match (numeric_attribute(&start, b"min"), numeric_attribute(&start, b"max")) {
                        (Some(min), Some(max)) if min == max => Some(min),
                        _ => None,
                    };
                match single.and_then(|column| widths.get(&column).map(|width| (column, *width))) {
                    Some((column, width)) => {
                        writer.write_event(Event::Empty(column_with_width(&start, width)))?;
                        written_widths.insert(column, ());
                    }
                    None => writer.write_event(Event::Empty(start))?,
                }
            }
            Event::End(end) if end.name().as_ref() == b"cols" => {
                write_remaining_columns(&mut writer, widths, &mut written_widths)?;
                in_cols = false;
                writer.write_event(Event::End(end))?;
            }
            Event::Start(start) if start.name().as_ref() == b"sheetData" => {
                write_missing_cols(&mut writer, widths, &mut written_widths, &mut has_cols)?;
                in_sheet_data = true;
                writer.write_event(Event::Start(start))?;
            }
            Event::Empty(start) if start.name().as_ref() == b"sheetData" => {
                write_missing_cols(&mut writer, widths, &mut written_widths, &mut has_cols)?;
                writer.write_event(Event::Start(start))?;
                write_prepared_rows(&mut writer, edits, &mut cursor, None, &columns)?;
                writer.write_event(Event::End(BytesEnd::new("sheetData")))?;
            }
            Event::Start(start) if in_sheet_data && start.name().as_ref() == b"row" => {
                let row = row_number(&start);
                write_prepared_rows(&mut writer, edits, &mut cursor, Some(row), &columns)?;
                current_row = Some(row);
                writer.write_event(Event::Start(start))?;
            }
            // A self-closing row carries height and style, so grow it in place rather than
            // emitting a second row element with the same number.
            Event::Empty(start) if in_sheet_data && start.name().as_ref() == b"row" => {
                let row = row_number(&start);
                write_prepared_rows(&mut writer, edits, &mut cursor, Some(row), &columns)?;
                if cursor < edits.len() && edits[cursor].row == row {
                    writer.write_event(Event::Start(start))?;
                    write_prepared_cells_in_row(&mut writer, edits, &mut cursor, row, &columns)?;
                    writer.write_event(Event::End(BytesEnd::new("row")))?;
                } else {
                    writer.write_event(Event::Empty(start))?;
                }
            }
            Event::Start(start)
                if in_sheet_data && current_row.is_some() && start.name().as_ref() == b"c" =>
            {
                match cell_position(&start) {
                    Some((row, column)) => {
                        write_prepared_cells_before(
                            &mut writer,
                            edits,
                            &mut cursor,
                            row,
                            column,
                            &columns,
                        )?;
                        if matched_cell(edits, cursor, row, column) {
                            skip_element(&mut reader)?;
                            write_prepared_cell(
                                &mut writer,
                                Some(&start),
                                &edits[cursor],
                                &columns,
                            )?;
                            cursor += 1;
                        } else {
                            writer.write_event(Event::Start(start))?;
                        }
                    }
                    None => writer.write_event(Event::Start(start))?,
                }
            }
            Event::Empty(start)
                if in_sheet_data && current_row.is_some() && start.name().as_ref() == b"c" =>
            {
                match cell_position(&start) {
                    Some((row, column)) => {
                        write_prepared_cells_before(
                            &mut writer,
                            edits,
                            &mut cursor,
                            row,
                            column,
                            &columns,
                        )?;
                        if matched_cell(edits, cursor, row, column) {
                            write_prepared_cell(
                                &mut writer,
                                Some(&start),
                                &edits[cursor],
                                &columns,
                            )?;
                            cursor += 1;
                        } else {
                            writer.write_event(Event::Empty(start))?;
                        }
                    }
                    None => writer.write_event(Event::Empty(start))?,
                }
            }
            Event::End(end) if in_sheet_data && end.name().as_ref() == b"row" => {
                if let Some(row) = current_row {
                    write_prepared_cells_in_row(&mut writer, edits, &mut cursor, row, &columns)?;
                }
                current_row = None;
                writer.write_event(Event::End(end))?;
            }
            Event::End(end) if end.name().as_ref() == b"sheetData" => {
                write_prepared_rows(&mut writer, edits, &mut cursor, None, &columns)?;
                in_sheet_data = false;
                writer.write_event(Event::End(end))?;
            }
            Event::Eof => break,
            event => writer.write_event(event)?,
        }
    }
    if cursor != edits.len() {
        return Err(ConvertError::malformed("batch spreadsheet edits were not fully applied"));
    }
    if written_widths.len() != widths.len() {
        return Err(ConvertError::malformed("batch spreadsheet column widths were not applied"));
    }
    Ok(writer.into_inner())
}

fn matched_cell(edits: &[PreparedBatchCellEdit], cursor: usize, row: u32, column: u32) -> bool {
    cursor < edits.len() && edits[cursor].row == row && edits[cursor].column == column
}

fn write_prepared_cells_before(
    writer: &mut Writer<Vec<u8>>,
    edits: &[PreparedBatchCellEdit],
    cursor: &mut usize,
    row: u32,
    column: u32,
    columns: &[(u32, u32, String)],
) -> Result<(), ConvertError> {
    while *cursor < edits.len() && edits[*cursor].row == row && edits[*cursor].column < column {
        write_prepared_cell(writer, None, &edits[*cursor], columns)?;
        *cursor += 1;
    }
    Ok(())
}

pub(crate) fn skip_element(reader: &mut Reader<&[u8]>) -> Result<(), ConvertError> {
    let mut depth = 1usize;
    while depth > 0 {
        match reader.read_event().map_err(xml_error)? {
            Event::Start(_) => depth += 1,
            Event::End(_) => depth -= 1,
            Event::Eof => return Err(ConvertError::malformed("unterminated XLSX cell")),
            _ => {}
        }
    }
    Ok(())
}

fn row_number(start: &BytesStart<'_>) -> u32 {
    numeric_attribute(start, b"r").unwrap_or(0)
}

fn cell_position(start: &BytesStart<'_>) -> Option<(u32, u32)> {
    let reference = attribute_value(start, b"r")?;
    parse_address(std::str::from_utf8(&reference).ok()?).ok()
}

/// Attribute value borrowed from the element, so hot-path lookups do not allocate.
pub(crate) fn attribute_value<'a>(start: &'a BytesStart<'a>, name: &[u8]) -> Option<Cow<'a, [u8]>> {
    start.attributes().flatten().find(|attr| attr.key.as_ref() == name).map(|attr| attr.value)
}

pub(crate) fn numeric_attribute(start: &BytesStart<'_>, name: &[u8]) -> Option<u32> {
    let value = attribute_value(start, name)?;
    std::str::from_utf8(&value).ok()?.parse().ok()
}

pub(crate) fn record_column_style(start: &BytesStart<'_>, columns: &mut Vec<(u32, u32, String)>) {
    let Some(style) = attribute(start, b"style").and_then(|value| String::from_utf8(value).ok())
    else {
        return;
    };
    if let (Some(min), Some(max)) =
        (numeric_attribute(start, b"min"), numeric_attribute(start, b"max"))
    {
        columns.push((min, max, style));
    }
}

/// Set width on an existing column while keeping its style, visibility and outline.
fn column_with_width(original: &BytesStart<'_>, width: f64) -> BytesStart<'static> {
    let mut replacement = BytesStart::new("col");
    for attr in original.attributes().flatten() {
        if attr.key.as_ref() != b"width" && attr.key.as_ref() != b"customWidth" {
            replacement.push_attribute(attr);
        }
    }
    replacement.push_attribute(("width", width.to_string().as_str()));
    replacement.push_attribute(("customWidth", "1"));
    replacement
}

fn write_remaining_columns(
    writer: &mut Writer<Vec<u8>>,
    widths: &BTreeMap<u32, f64>,
    written: &mut BTreeMap<u32, ()>,
) -> Result<(), ConvertError> {
    for (column, width) in widths {
        if written.insert(*column, ()).is_none() {
            write_column(writer, *column, *width)?;
        }
    }
    Ok(())
}

/// Add the whole cols block when the worksheet has none and widths were requested.
fn write_missing_cols(
    writer: &mut Writer<Vec<u8>>,
    widths: &BTreeMap<u32, f64>,
    written: &mut BTreeMap<u32, ()>,
    has_cols: &mut bool,
) -> Result<(), ConvertError> {
    if *has_cols || widths.is_empty() {
        return Ok(());
    }
    *has_cols = true;
    writer.write_event(Event::Start(BytesStart::new("cols")))?;
    write_remaining_columns(writer, widths, written)?;
    writer.write_event(Event::End(BytesEnd::new("cols")))?;
    Ok(())
}

/// Part names of a package plus the bodies the caller asked for.
struct ArchiveSelection {
    names: Vec<String>,
    parts: BTreeMap<String, Vec<u8>>,
}

/// Read part names once, decompressing only the parts the batch actually rewrites.
fn archive_selected_parts(
    bytes: &[u8],
    wanted: &[String],
) -> Result<ArchiveSelection, ConvertError> {
    let mut archive = zip::ZipArchive::new(Cursor::new(bytes)).map_err(|error| {
        ConvertError::malformed(format!("not a readable XLSX archive: {error}"))
    })?;
    let mut names = Vec::new();
    let mut parts = BTreeMap::new();
    for index in 0..archive.len() {
        let mut file = archive.by_index(index).map_err(zip_error)?;
        if file.is_dir() {
            continue;
        }
        let name = file.name().to_string();
        if wanted.contains(&name) {
            let mut body = Vec::new();
            file.read_to_end(&mut body)?;
            parts.insert(name.clone(), body);
        }
        names.push(name);
    }
    names.sort();
    Ok(ArchiveSelection { names, parts })
}

/// Commit every replacement and addition in one archive pass.
///
/// Untouched entries are raw-copied, so their stored bytes are never inflated and
/// re-deflated. Replacements are looked up by name in a map, never by rescanning a list.
pub(crate) fn commit_archive_raw(
    bytes: &[u8],
    replacements: &BTreeMap<&str, &[u8]>,
    additions: &[(&str, &[u8])],
) -> Result<Vec<u8>, ConvertError> {
    let mut input = zip::ZipArchive::new(Cursor::new(bytes)).map_err(zip_error)?;
    commit_open_archive_raw(&mut input, replacements, additions)
}

/// Commit an archive that the caller already opened to read its changed parts.
pub(crate) fn commit_open_archive_raw(
    input: &mut zip::ZipArchive<Cursor<&[u8]>>,
    replacements: &BTreeMap<&str, &[u8]>,
    additions: &[(&str, &[u8])],
) -> Result<Vec<u8>, ConvertError> {
    let mut output = zip::ZipWriter::new(Cursor::new(Vec::new()));
    for index in 0..input.len() {
        let file = input.by_index_raw(index).map_err(zip_error)?;
        let options = zip::write::SimpleFileOptions::default()
            .compression_method(file.compression())
            .last_modified_time(file.last_modified().unwrap_or_default());
        let replacement = replacements.get(file.name()).copied();
        if file.is_dir() {
            let name = file.name().to_string();
            drop(file);
            output.add_directory(name, options).map_err(zip_error)?;
            continue;
        }
        match replacement {
            Some(body) => {
                let name = file.name().to_string();
                drop(file);
                output.start_file(name, options).map_err(zip_error)?;
                output.write_all(body)?;
            }
            None => output.raw_copy_file(file).map_err(zip_error)?,
        }
    }
    for (name, body) in additions {
        output.start_file(*name, zip::write::SimpleFileOptions::default()).map_err(zip_error)?;
        output.write_all(body)?;
    }
    Ok(output.finish().map_err(zip_error)?.into_inner())
}

/// Replace parts while copying every untouched entry's stored bytes without recompressing.
fn replace_archive_parts_raw(
    bytes: &[u8],
    replacements: &BTreeMap<String, Vec<u8>>,
) -> Result<Vec<u8>, ConvertError> {
    let borrowed: BTreeMap<&str, &[u8]> =
        replacements.iter().map(|(name, body)| (name.as_str(), body.as_slice())).collect();
    commit_archive_raw(bytes, &borrowed, &[])
}

/// One cell in a newly built workbook.
#[derive(Debug, Clone, Default, PartialEq)]
pub struct XlsxBuildCell {
    /// Scalar value. Omit for a blank cell.
    pub value: Option<XlsxValue>,
    /// Formula without the leading equals sign.
    pub formula: Option<String>,
    /// Zero-based style index from the workbook style list.
    pub style: Option<u32>,
}

/// Reusable cell style for generated report workbooks.
#[derive(Debug, Clone, Default, PartialEq)]
pub struct XlsxBuildStyle {
    /// Use a bold font.
    pub bold: bool,
    /// ARGB font colour.
    pub font_color: Option<String>,
    /// ARGB solid fill colour.
    pub fill_color: Option<String>,
    /// Wrap cell text.
    pub wrap_text: bool,
    /// OOXML horizontal alignment name.
    pub horizontal_alignment: Option<String>,
    /// OOXML vertical alignment name.
    pub vertical_alignment: Option<String>,
    /// Excel number-format code reserved for future style expansion.
    pub number_format: Option<String>,
}

/// One worksheet in a newly built workbook.
#[derive(Debug, Clone, PartialEq)]
pub struct XlsxBuildSheet {
    /// Excel sheet name.
    pub name: String,
    /// Rectangular or ragged rows in source order.
    pub rows: Vec<Vec<XlsxBuildCell>>,
    /// Column widths in worksheet order.
    pub column_widths: Vec<f64>,
    /// Row heights in worksheet order.
    pub row_heights: Vec<f64>,
    /// Optional auto-filter range.
    pub auto_filter: Option<String>,
    /// Visible, hidden or very hidden.
    pub visibility: SpreadsheetSheetVisibility,
    /// Apply basic worksheet protection.
    pub protected: bool,
    /// Freeze this many leading rows.
    pub frozen_rows: u32,
    /// List validations written onto the worksheet.
    pub validations: Vec<XlsxBuildValidation>,
}

/// One data-validation rule emitted by [`xlsx_build`].
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct XlsxBuildValidation {
    /// A1 range the rule applies to.
    pub sqref: String,
    /// List formula (`formula1`).
    pub formula: String,
}

impl Default for XlsxBuildSheet {
    fn default() -> Self {
        Self {
            name: String::new(),
            rows: Vec::new(),
            column_widths: Vec::new(),
            row_heights: Vec::new(),
            auto_filter: None,
            visibility: SpreadsheetSheetVisibility::Visible,
            protected: false,
            frozen_rows: 0,
            validations: Vec::new(),
        }
    }
}

/// Complete, bounded report-workbook input.
#[derive(Debug, Clone, Default, PartialEq)]
pub struct XlsxBuildWorkbook {
    /// Ordered worksheets.
    pub sheets: Vec<XlsxBuildSheet>,
    /// Styles addressed by cells.
    pub styles: Vec<XlsxBuildStyle>,
}

/// Build a new XLSX report workbook from typed sheets, cells and styles.
pub fn xlsx_build(spec: &XlsxBuildWorkbook) -> Result<Vec<u8>, ConvertError> {
    if spec.sheets.is_empty() {
        return Err(ConvertError::malformed("XLSX workbook requires at least one sheet"));
    }
    let mut names = std::collections::HashSet::new();
    for sheet in &spec.sheets {
        validate_sheet_name(&sheet.name)?;
        if !names.insert(sheet.name.to_lowercase()) {
            return Err(ConvertError::malformed("XLSX sheet names must be unique"));
        }
        for row in &sheet.rows {
            for cell in row {
                if cell.formula.is_some() && cell.value.is_some() {
                    return Err(ConvertError::malformed(
                        "generated XLSX cell cannot contain both a value and a formula",
                    ));
                }
                if cell.style.is_some_and(|index| index as usize >= spec.styles.len()) {
                    return Err(ConvertError::malformed(
                        "generated XLSX cell style is out of range",
                    ));
                }
            }
        }
    }
    let mut output = zip::ZipWriter::new(Cursor::new(Vec::new()));
    let options = zip::write::SimpleFileOptions::default()
        .compression_method(zip::CompressionMethod::Deflated);
    let mut part = |name: &str, body: String| -> Result<(), ConvertError> {
        output.start_file(name, options).map_err(zip_error)?;
        output.write_all(body.as_bytes())?;
        Ok(())
    };
    part("[Content_Types].xml", build_content_types(spec.sheets.len()))?;
    part("_rels/.rels", build_root_rels())?;
    part("xl/workbook.xml", build_workbook(spec))?;
    part("xl/_rels/workbook.xml.rels", build_workbook_rels(spec.sheets.len()))?;
    part("xl/styles.xml", build_styles(&spec.styles))?;
    for (index, sheet) in spec.sheets.iter().enumerate() {
        part(&format!("xl/worksheets/sheet{}.xml", index + 1), build_sheet(sheet)?)?;
    }
    Ok(output.finish().map_err(zip_error)?.into_inner())
}

/// Rename a reader-produced worksheet in an existing workbook.
pub fn xlsx_rename_sheet(
    bytes: &[u8],
    sheet: &SourceLocator,
    new_name: &str,
) -> Result<(Vec<u8>, PreservationLedger), ConvertError> {
    validate_sheet_name(new_name)?;
    if sheet.format != "xlsx" || sheet.kind != SourceNodeKind::Sheet {
        return Err(ConvertError::Unsupported(
            "sheet rename requires an XLSX sheet locator".into(),
        ));
    }
    let old_name = sheet
        .native_name
        .as_deref()
        .ok_or_else(|| ConvertError::malformed("sheet locator has no name"))?;
    let original = archive_parts(bytes)?;
    let workbook = original
        .get("xl/workbook.xml")
        .ok_or_else(|| ConvertError::MissingPart { part: "xl/workbook.xml".into() })?;
    let changed = rewrite_sheet_name(workbook, old_name, new_name)?;
    write_changed_part(bytes, &original, "xl/workbook.xml", &changed, "addressed sheet rename")
}

/// Set a worksheet's workbook `state` without rebuilding the package.
pub fn xlsx_set_sheet_visibility(
    bytes: &[u8],
    sheet: &SourceLocator,
    visibility: SpreadsheetSheetVisibility,
) -> Result<(Vec<u8>, PreservationLedger), ConvertError> {
    if sheet.format != "xlsx" || sheet.kind != SourceNodeKind::Sheet {
        return Err(ConvertError::Unsupported(
            "sheet visibility requires an XLSX sheet locator".into(),
        ));
    }
    let name = sheet
        .native_name
        .as_deref()
        .ok_or_else(|| ConvertError::malformed("sheet locator has no name"))?;
    let original = archive_parts(bytes)?;
    let workbook = original
        .get("xl/workbook.xml")
        .ok_or_else(|| ConvertError::MissingPart { part: "xl/workbook.xml".into() })?;
    let changed = rewrite_sheet_visibility(workbook, name, visibility)?;
    write_changed_part(bytes, &original, "xl/workbook.xml", &changed, "addressed sheet visibility")
}

/// Apply the fill and wrapping style used by Glinda's existing template writers.
pub fn xlsx_style_cell_at(
    bytes: &[u8],
    sheet: &SourceLocator,
    address: &str,
    fill_color: Option<&str>,
    wrap_text: bool,
) -> Result<(Vec<u8>, PreservationLedger), ConvertError> {
    if sheet.format != "xlsx"
        || sheet.kind != SourceNodeKind::Sheet
        || !sheet.part.starts_with("xl/worksheets/")
    {
        return Err(ConvertError::Unsupported(
            "cell styling requires a reader-produced XLSX sheet locator".into(),
        ));
    }
    parse_address(address)?;
    const STYLES: &str = "xl/styles.xml";
    let selection = archive_selected_parts(bytes, &[sheet.part.clone(), STYLES.to_string()])?;
    let worksheet = selection
        .parts
        .get(&sheet.part)
        .ok_or_else(|| ConvertError::MissingPart { part: sheet.part.clone() })?;
    let styles = selection
        .parts
        .get(STYLES)
        .ok_or_else(|| ConvertError::MissingPart { part: STYLES.into() })?;
    let (changed_styles, style_index) = append_cell_style(styles, fill_color, wrap_text)?;
    // One worksheet scan answers cell existence; a full semantic workbook parse is not needed.
    let with_cell = if worksheet_contains_cell(worksheet, address)? {
        None
    } else {
        Some(rewrite_cell(worksheet, address, &XlsxCellEdit::Clear, true)?)
    };
    let changed_sheet = rewrite_cell_style(
        with_cell.as_deref().unwrap_or(worksheet.as_slice()),
        address,
        style_index,
    )?;
    let replacements: BTreeMap<&str, &[u8]> = BTreeMap::from([
        (STYLES, changed_styles.as_slice()),
        (sheet.part.as_str(), changed_sheet.as_slice()),
    ]);
    let output = commit_archive_raw(bytes, &replacements, &[])?;
    let ledger = commit_ledger(
        &selection.names,
        &selection.parts,
        &replacements,
        &[],
        "addressed cell style",
    );
    Ok((output, ledger))
}

/// True when the worksheet already carries a `c` element for this A1 address.
fn worksheet_contains_cell(xml: &[u8], address: &str) -> Result<bool, ConvertError> {
    let mut reader = Reader::from_reader(xml);
    let target = address.as_bytes();
    loop {
        match reader.read_event().map_err(xml_error)? {
            Event::Start(start) | Event::Empty(start)
                if start.name().as_ref() == b"c"
                    && attribute(&start, b"r").as_deref() == Some(target) =>
            {
                return Ok(true);
            }
            Event::Eof => return Ok(false),
            _ => {}
        }
    }
}

/// Set one worksheet column width without rebuilding the workbook.
pub fn xlsx_set_column_width(
    bytes: &[u8],
    sheet: &SourceLocator,
    column: u32,
    width: f64,
) -> Result<(Vec<u8>, PreservationLedger), ConvertError> {
    if column == 0 || column > 16_384 || !width.is_finite() || width <= 0.0 {
        return Err(ConvertError::malformed("invalid XLSX column width"));
    }
    if sheet.format != "xlsx" || sheet.kind != SourceNodeKind::Sheet {
        return Err(ConvertError::Unsupported(
            "column width requires an XLSX sheet locator".into(),
        ));
    }
    let original = archive_parts(bytes)?;
    let worksheet = original
        .get(&sheet.part)
        .ok_or_else(|| ConvertError::MissingPart { part: sheet.part.clone() })?;
    let changed = rewrite_column_width(worksheet, column, width)?;
    write_changed_part(bytes, &original, &sheet.part, &changed, "addressed column width")
}

/// Add one empty worksheet to an existing workbook while preserving all existing parts.
pub fn xlsx_add_sheet(
    bytes: &[u8],
    workbook: &SourceLocator,
    name: &str,
) -> Result<(Vec<u8>, PreservationLedger), ConvertError> {
    validate_sheet_name(name)?;
    if workbook.format != "xlsx" || workbook.kind != SourceNodeKind::Workbook {
        return Err(ConvertError::Unsupported(
            "sheet addition requires an XLSX workbook locator".into(),
        ));
    }
    let original = archive_parts(bytes)?;
    let workbook_xml = std::str::from_utf8(&original["xl/workbook.xml"])
        .map_err(|_| ConvertError::malformed("workbook XML is not UTF-8"))?;
    if workbook_xml.contains(&format!("name=\"{}\"", xml_text(name))) {
        return Err(ConvertError::malformed("XLSX sheet name already exists"));
    }
    let mut number = 1u32;
    while original.contains_key(&format!("xl/worksheets/sheet{number}.xml")) {
        number += 1;
    }
    let rid = format!("rIdGlinda{number}");
    let sheet_id = number;
    let workbook_changed = insert_before(
        workbook_xml,
        "</sheets>",
        &format!(r#"<sheet name="{}" sheetId="{}" r:id="{}"/>"#, xml_text(name), sheet_id, rid),
    )?;
    let rels = std::str::from_utf8(&original["xl/_rels/workbook.xml.rels"])
        .map_err(|_| ConvertError::malformed("workbook relationships are not UTF-8"))?;
    let rels_changed = insert_before(
        rels,
        "</Relationships>",
        &format!(
            r#"<Relationship Id="{}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet{}.xml"/>"#,
            rid, number
        ),
    )?;
    let types = std::str::from_utf8(&original["[Content_Types].xml"])
        .map_err(|_| ConvertError::malformed("content types are not UTF-8"))?;
    let types_changed = insert_before(
        types,
        "</Types>",
        &format!(
            r#"<Override PartName="/xl/worksheets/sheet{}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>"#,
            number
        ),
    )?;
    let sheet_xml = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData/></worksheet>"#;
    let new_part = format!("xl/worksheets/sheet{number}.xml");
    let replacements: BTreeMap<&str, &[u8]> = BTreeMap::from([
        ("xl/workbook.xml", workbook_changed.as_bytes()),
        ("xl/_rels/workbook.xml.rels", rels_changed.as_bytes()),
        ("[Content_Types].xml", types_changed.as_bytes()),
    ]);
    let additions: [(&str, &[u8]); 1] = [(new_part.as_str(), sheet_xml.as_bytes())];
    let output = commit_archive_raw(bytes, &replacements, &additions)?;
    let names: Vec<String> = original.keys().cloned().collect();
    let ledger = commit_ledger(&names, &original, &replacements, &additions, "sheet addition");
    Ok((output, ledger))
}

pub(crate) fn insert_before(
    text: &str,
    marker: &str,
    addition: &str,
) -> Result<String, ConvertError> {
    let index = text
        .find(marker)
        .ok_or_else(|| ConvertError::malformed(format!("missing XML marker {marker}")))?;
    let mut output = text.to_string();
    output.insert_str(index, addition);
    Ok(output)
}

/// Test-only convenience wrapper over `commit_archive_raw`.
#[cfg(test)]
fn rewrite_archive_parts(
    bytes: &[u8],
    replacements: &[(&str, &[u8])],
    added: Option<(&str, &[u8])>,
) -> Result<Vec<u8>, ConvertError> {
    let map: BTreeMap<&str, &[u8]> = replacements.iter().copied().collect();
    let additions: Vec<(&str, &[u8])> = added.into_iter().collect();
    commit_archive_raw(bytes, &map, &additions)
}

/// Preservation entries for one commit, without reopening the archive.
///
/// Raw-copied entries are byte-identical by construction, so only the parts this
/// commit actually wrote need comparing.
fn commit_ledger(
    names: &[String],
    unchanged: &BTreeMap<String, Vec<u8>>,
    replacements: &BTreeMap<&str, &[u8]>,
    additions: &[(&str, &[u8])],
    reason: &str,
) -> PreservationLedger {
    let mut entries: Vec<PreservationEntry> = names
        .iter()
        .map(|name| {
            let identical = match replacements.get(name.as_str()) {
                Some(body) => unchanged.get(name).is_some_and(|before| before == body),
                None => true,
            };
            PreservationEntry {
                part: name.clone(),
                byte_identical: identical,
                reason: if identical { String::new() } else { reason.into() },
            }
        })
        .collect();
    for (name, _) in additions {
        entries.push(PreservationEntry {
            part: (*name).to_string(),
            byte_identical: false,
            reason: reason.into(),
        });
    }
    PreservationLedger { entries }
}

pub(crate) fn write_column(
    writer: &mut Writer<Vec<u8>>,
    column: u32,
    width: f64,
) -> Result<(), ConvertError> {
    let mut start = BytesStart::new("col");
    let column = column.to_string();
    let width = width.to_string();
    start.push_attribute(("min", column.as_str()));
    start.push_attribute(("max", column.as_str()));
    start.push_attribute(("width", width.as_str()));
    start.push_attribute(("customWidth", "1"));
    writer.write_event(Event::Empty(start))?;
    Ok(())
}

fn rewrite_column_width(xml: &[u8], column: u32, width: f64) -> Result<Vec<u8>, ConvertError> {
    let mut reader = Reader::from_reader(xml);
    reader.config_mut().trim_text(false);
    let mut writer = Writer::new(Vec::new());
    let mut in_cols = false;
    let mut found = false;
    let mut has_cols = false;
    loop {
        match reader.read_event().map_err(xml_error)? {
            Event::Start(start) if start.name().as_ref() == b"cols" => {
                has_cols = true;
                in_cols = true;
                writer.write_event(Event::Start(start.into_owned()))?;
            }
            Event::Empty(start)
                if in_cols
                    && start.name().as_ref() == b"col"
                    && attribute(&start, b"min").as_deref()
                        == Some(column.to_string().as_bytes())
                    && attribute(&start, b"max").as_deref()
                        == Some(column.to_string().as_bytes()) =>
            {
                write_column(&mut writer, column, width)?;
                found = true;
            }
            Event::End(end) if end.name().as_ref() == b"cols" => {
                if !found {
                    write_column(&mut writer, column, width)?;
                }
                in_cols = false;
                writer.write_event(Event::End(end.into_owned()))?;
            }
            Event::Start(start) if start.name().as_ref() == b"sheetData" && !has_cols => {
                writer.write_event(Event::Start(BytesStart::new("cols")))?;
                write_column(&mut writer, column, width)?;
                writer.write_event(Event::End(BytesEnd::new("cols")))?;
                writer.write_event(Event::Start(start.into_owned()))?;
            }
            Event::Eof => break,
            event => writer.write_event(event.into_owned())?,
        }
    }
    Ok(writer.into_inner())
}

fn append_cell_style(
    xml: &[u8],
    fill_color: Option<&str>,
    wrap_text: bool,
) -> Result<(Vec<u8>, u32), ConvertError> {
    let text =
        std::str::from_utf8(xml).map_err(|_| ConvertError::malformed("styles XML is not UTF-8"))?;
    let fill_count = text.matches("<fill>").count() as u32;
    let cell_xfs_start = text
        .find("<cellXfs")
        .ok_or_else(|| ConvertError::malformed("styles XML has no cellXfs"))?;
    let cell_xfs_end = text[cell_xfs_start..]
        .find("</cellXfs>")
        .map(|i| i + cell_xfs_start)
        .ok_or_else(|| ConvertError::malformed("styles XML has no cellXfs end"))?;
    let style_index = text[cell_xfs_start..cell_xfs_end].matches("<xf").count() as u32;
    let fill = match fill_color {
        Some(color) => format!(
            r#"<fill><patternFill patternType="solid"><fgColor rgb="{}"/><bgColor indexed="64"/></patternFill></fill>"#,
            xml_text(color)
        ),
        None => r#"<fill><patternFill patternType="none"/></fill>"#.into(),
    };
    let xf = format!(
        r#"<xf numFmtId="0" fontId="0" fillId="{}" borderId="0" xfId="0" applyFill="1"{}>{}</xf>"#,
        fill_count,
        if wrap_text { " applyAlignment=\"1\"" } else { "" },
        if wrap_text { "<alignment wrapText=\"1\"/>" } else { "" }
    );
    let fills_end =
        text.find("</fills>").ok_or_else(|| ConvertError::malformed("styles XML has no fills"))?;
    let mut changed = text.to_string();
    changed.insert_str(fills_end, &fill);
    let shifted_xfs_end = cell_xfs_end + fill.len();
    changed.insert_str(shifted_xfs_end, &xf);
    Ok((changed.into_bytes(), style_index))
}

fn rewrite_cell_style(
    xml: &[u8],
    address: &str,
    style_index: u32,
) -> Result<Vec<u8>, ConvertError> {
    let mut reader = Reader::from_reader(xml);
    reader.config_mut().trim_text(false);
    let mut writer = Writer::new(Vec::new());
    let mut found = false;
    loop {
        match reader.read_event().map_err(xml_error)? {
            Event::Start(start)
                if start.name().as_ref() == b"c"
                    && attribute(&start, b"r").as_deref() == Some(address.as_bytes()) =>
            {
                writer.write_event(Event::Start(rewrite_reference_attr(
                    &start,
                    b"s",
                    &style_index.to_string(),
                )))?;
                found = true;
            }
            Event::Empty(start)
                if start.name().as_ref() == b"c"
                    && attribute(&start, b"r").as_deref() == Some(address.as_bytes()) =>
            {
                writer.write_event(Event::Empty(rewrite_reference_attr(
                    &start,
                    b"s",
                    &style_index.to_string(),
                )))?;
                found = true;
            }
            Event::Eof => break,
            event => writer.write_event(event.into_owned())?,
        }
    }
    if !found {
        return Err(ConvertError::malformed(format!("XLSX cell {address} is not present")));
    }
    Ok(writer.into_inner())
}

fn rewrite_sheet_name(xml: &[u8], old_name: &str, new_name: &str) -> Result<Vec<u8>, ConvertError> {
    let mut reader = Reader::from_reader(xml);
    reader.config_mut().trim_text(false);
    let mut writer = Writer::new(Vec::new());
    let mut found = false;
    loop {
        match reader.read_event().map_err(xml_error)? {
            Event::Empty(start)
                if start.name().as_ref() == b"sheet"
                    && attribute(&start, b"name").as_deref() == Some(old_name.as_bytes()) =>
            {
                writer
                    .write_event(Event::Empty(rewrite_reference_attr(&start, b"name", new_name)))?;
                found = true;
            }
            Event::Start(start)
                if start.name().as_ref() == b"sheet"
                    && attribute(&start, b"name").as_deref() == Some(old_name.as_bytes()) =>
            {
                writer
                    .write_event(Event::Start(rewrite_reference_attr(&start, b"name", new_name)))?;
                found = true;
            }
            Event::Eof => break,
            event => writer.write_event(event.into_owned())?,
        }
    }
    if !found {
        return Err(ConvertError::malformed(format!("workbook has no sheet {old_name}")));
    }
    Ok(writer.into_inner())
}

fn rewrite_sheet_visibility(
    xml: &[u8],
    name: &str,
    visibility: SpreadsheetSheetVisibility,
) -> Result<Vec<u8>, ConvertError> {
    let mut reader = Reader::from_reader(xml);
    reader.config_mut().trim_text(false);
    let mut writer = Writer::new(Vec::new());
    let mut found = false;
    loop {
        match reader.read_event().map_err(xml_error)? {
            Event::Empty(start)
                if start.name().as_ref() == b"sheet"
                    && attribute(&start, b"name").as_deref() == Some(name.as_bytes()) =>
            {
                writer.write_event(Event::Empty(rewrite_sheet_state(&start, visibility)?))?;
                found = true;
            }
            Event::Start(start)
                if start.name().as_ref() == b"sheet"
                    && attribute(&start, b"name").as_deref() == Some(name.as_bytes()) =>
            {
                writer.write_event(Event::Start(rewrite_sheet_state(&start, visibility)?))?;
                found = true;
            }
            Event::Eof => break,
            event => writer.write_event(event.into_owned())?,
        }
    }
    if !found {
        return Err(ConvertError::malformed(format!("workbook has no sheet {name}")));
    }
    Ok(writer.into_inner())
}

fn rewrite_sheet_state(
    start: &BytesStart<'_>,
    visibility: SpreadsheetSheetVisibility,
) -> Result<BytesStart<'static>, ConvertError> {
    let mut replacement =
        BytesStart::new(String::from_utf8_lossy(start.name().as_ref()).into_owned());
    for attr in start.attributes().flatten() {
        if attr.key.as_ref() != b"state" {
            replacement.push_attribute(attr);
        }
    }
    match visibility {
        SpreadsheetSheetVisibility::Visible => {}
        SpreadsheetSheetVisibility::Hidden => replacement.push_attribute(("state", "hidden")),
        SpreadsheetSheetVisibility::VeryHidden => {
            replacement.push_attribute(("state", "veryHidden"))
        }
        SpreadsheetSheetVisibility::Unknown => {
            return Err(ConvertError::malformed(
                "sheet visibility must be visible, hidden, or veryHidden",
            ));
        }
    }
    Ok(replacement)
}

pub(crate) fn validate_sheet_name(name: &str) -> Result<(), ConvertError> {
    if name.is_empty()
        || name.chars().count() > 31
        || name
            .chars()
            .any(|character| matches!(character, ':' | '\\' | '/' | '?' | '*' | '[' | ']'))
    {
        return Err(ConvertError::malformed("invalid XLSX sheet name"));
    }
    Ok(())
}

pub(crate) fn xml_text(value: &str) -> String {
    let Some(first) = value.find(['&', '<', '>', '"', '\'']) else {
        return value.to_string();
    };
    let mut escaped = String::with_capacity(value.len() + 8);
    escaped.push_str(&value[..first]);
    for character in value[first..].chars() {
        escaped.push_str(match character {
            '&' => "&amp;",
            '<' => "&lt;",
            '>' => "&gt;",
            '"' => "&quot;",
            '\'' => "&apos;",
            _ => {
                escaped.push(character);
                continue;
            }
        });
    }
    escaped
}

fn build_content_types(sheet_count: usize) -> String {
    let sheets = (1..=sheet_count)
        .map(|index| format!(r#"<Override PartName="/xl/worksheets/sheet{index}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>"#))
        .collect::<String>();
    format!(
        r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>{sheets}</Types>"#
    )
}

fn build_root_rels() -> String {
    r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>"#.into()
}

fn build_workbook(spec: &XlsxBuildWorkbook) -> String {
    let sheets = spec
        .sheets
        .iter()
        .enumerate()
        .map(|(index, sheet)| {
            let state = match sheet.visibility {
                SpreadsheetSheetVisibility::Hidden => " state=\"hidden\"",
                SpreadsheetSheetVisibility::VeryHidden => " state=\"veryHidden\"",
                _ => "",
            };
            format!(
                r#"<sheet name="{}" sheetId="{}"{} r:id="rId{}"/>"#,
                xml_text(&sheet.name),
                index + 1,
                state,
                index + 1
            )
        })
        .collect::<String>();
    format!(
        r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets>{sheets}</sheets></workbook>"#
    )
}

fn build_workbook_rels(sheet_count: usize) -> String {
    let mut rels = (1..=sheet_count)
        .map(|index| format!(r#"<Relationship Id="rId{index}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet{index}.xml"/>"#))
        .collect::<String>();
    rels.push_str(&format!(r#"<Relationship Id="rId{}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>"#, sheet_count + 1));
    format!(
        r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">{rels}</Relationships>"#
    )
}

fn color(value: &Option<String>) -> String {
    value.as_ref().map(|value| format!(r#"<color rgb="{}"/>"#, xml_text(value))).unwrap_or_default()
}

fn build_styles(styles: &[XlsxBuildStyle]) -> String {
    let custom_formats = styles
        .iter()
        .enumerate()
        .filter_map(|(index, style)| {
            style.number_format.as_ref().map(|format| {
                format!(r#"<numFmt numFmtId="{}" formatCode="{}"/>"#, 164 + index, xml_text(format))
            })
        })
        .collect::<String>();
    let num_formats = if custom_formats.is_empty() {
        String::new()
    } else {
        format!(
            "<numFmts count=\"{}\">{custom_formats}</numFmts>",
            styles.iter().filter(|style| style.number_format.is_some()).count()
        )
    };
    let fonts = styles
        .iter()
        .map(|style| {
            format!(
                "<font><sz val=\"11\"/><name val=\"Aptos\"/>{}{}</font>",
                if style.bold { "<b/>" } else { "" },
                color(&style.font_color)
            )
        })
        .collect::<String>();
    let fills = styles.iter().map(|style| match &style.fill_color {
        Some(value) => format!(r#"<fill><patternFill patternType="solid"><fgColor rgb="{}"/><bgColor indexed="64"/></patternFill></fill>"#, xml_text(value)),
        None => r#"<fill><patternFill patternType="none"/></fill>"#.into(),
    }).collect::<String>();
    let xfs = styles.iter().enumerate().map(|(index, style)| {
        let alignment = if style.wrap_text || style.horizontal_alignment.is_some() || style.vertical_alignment.is_some() {
            format!(r#"<alignment{}{}{} />"#,
                style.horizontal_alignment.as_ref().map(|v| format!(" horizontal=\"{}\"", xml_text(v))).unwrap_or_default(),
                style.vertical_alignment.as_ref().map(|v| format!(" vertical=\"{}\"", xml_text(v))).unwrap_or_default(),
                if style.wrap_text { " wrapText=\"1\"" } else { "" })
        } else { String::new() };
        let number_format = if style.number_format.is_some() { 164 + index } else { 0 };
        format!(r#"<xf numFmtId="{}" fontId="{}" fillId="{}" borderId="0" xfId="0" applyFont="1" applyFill="1"{}{}>{}</xf>"#, number_format, index + 1, index + 2, if alignment.is_empty() { "" } else { " applyAlignment=\"1\"" }, if style.number_format.is_some() { " applyNumberFormat=\"1\"" } else { "" }, alignment)
    }).collect::<String>();
    format!(
        r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">{num_formats}<fonts count="{}"><font><sz val="11"/><name val="Aptos"/></font>{fonts}</fonts><fills count="{}"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill>{fills}</fills><borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="{}"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>{xfs}</cellXfs></styleSheet>"#,
        styles.len() + 1,
        styles.len() + 2,
        styles.len() + 1
    )
}

fn column_name(mut column: usize) -> String {
    let mut result = String::new();
    column += 1;
    while column > 0 {
        let remainder = (column - 1) % 26;
        result.insert(0, (b'A' + remainder as u8) as char);
        column = (column - 1) / 26;
    }
    result
}

fn build_sheet(sheet: &XlsxBuildSheet) -> Result<String, ConvertError> {
    let columns = if sheet.column_widths.is_empty() {
        String::new()
    } else {
        format!(
            "<cols>{}</cols>",
            sheet
                .column_widths
                .iter()
                .enumerate()
                .map(|(index, width)| format!(
                    r#"<col min="{}" max="{}" width="{}" customWidth="1"/>"#,
                    index + 1,
                    index + 1,
                    width
                ))
                .collect::<String>()
        )
    };
    let mut rows = String::new();
    for (row_index, row) in sheet.rows.iter().enumerate() {
        let height = sheet
            .row_heights
            .get(row_index)
            .map(|height| format!(" ht=\"{height}\" customHeight=\"1\""))
            .unwrap_or_default();
        rows.push_str(&format!("<row r=\"{}\"{}>", row_index + 1, height));
        for (column_index, cell) in row.iter().enumerate() {
            if cell.value.is_none() && cell.formula.is_none() && cell.style.is_none() {
                continue;
            }
            let address = format!("{}{}", column_name(column_index), row_index + 1);
            let style = cell.style.map(|index| format!(" s=\"{}\"", index + 1)).unwrap_or_default();
            if let Some(formula) = &cell.formula {
                rows.push_str(&format!(
                    r#"<c r="{address}"{style}><f>{}</f></c>"#,
                    xml_text(formula)
                ));
            } else if let Some(value) = &cell.value {
                match value {
                    XlsxValue::String(value) => rows.push_str(&format!(
                        r#"<c r="{address}"{style} t="inlineStr"><is><t{}>{}</t></is></c>"#,
                        if value.starts_with(char::is_whitespace)
                            || value.ends_with(char::is_whitespace)
                        {
                            " xml:space=\"preserve\""
                        } else {
                            ""
                        },
                        xml_text(value)
                    )),
                    XlsxValue::Number(value) => {
                        rows.push_str(&format!(r#"<c r="{address}"{style}><v>{value}</v></c>"#))
                    }
                    XlsxValue::Boolean(value) => rows.push_str(&format!(
                        r#"<c r="{address}"{style} t="b"><v>{}</v></c>"#,
                        if *value { 1 } else { 0 }
                    )),
                    XlsxValue::RichText(runs) => {
                        validate_rich_text_runs(runs)?;
                        rows.push_str(&format!(r#"<c r="{address}"{style} t="inlineStr"><is>"#));
                        for run in runs {
                            rows.push_str("<r>");
                            if let Some(color) = &run.font_color {
                                rows.push_str(&format!(r#"<rPr><color rgb="{color}"/></rPr>"#));
                            }
                            rows.push_str(&format!(
                                "<t{}>{}</t></r>",
                                if run.text.starts_with(char::is_whitespace)
                                    || run.text.ends_with(char::is_whitespace)
                                {
                                    " xml:space=\"preserve\""
                                } else {
                                    ""
                                },
                                xml_text(&run.text)
                            ));
                        }
                        rows.push_str("</is></c>");
                    }
                }
            } else {
                rows.push_str(&format!(r#"<c r="{address}"{style}/>"#));
            }
        }
        rows.push_str("</row>");
    }
    let filter = sheet
        .auto_filter
        .as_ref()
        .map(|reference| format!(r#"<autoFilter ref="{}"/>"#, xml_text(reference)))
        .unwrap_or_default();
    let protection = if sheet.protected {
        "<sheetProtection sheet=\"1\" objects=\"1\" scenarios=\"1\"/>"
    } else {
        ""
    };
    let validations = if sheet.validations.is_empty() {
        String::new()
    } else {
        format!(
            r#"<dataValidations count="{}">{}</dataValidations>"#,
            sheet.validations.len(),
            sheet
                .validations
                .iter()
                .map(|rule| format!(
                    r#"<dataValidation type="list" allowBlank="1" sqref="{}"><formula1>{}</formula1></dataValidation>"#,
                    xml_text(&rule.sqref),
                    xml_text(&rule.formula)
                ))
                .collect::<String>()
        )
    };
    let views = if sheet.frozen_rows == 0 {
        String::new()
    } else {
        format!(
            r#"<sheetViews><sheetView workbookViewId="0"><pane ySplit="{}" topLeftCell="A{}" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews>"#,
            sheet.frozen_rows,
            sheet.frozen_rows + 1
        )
    };
    Ok(format!(
        r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">{views}{columns}<sheetData>{rows}</sheetData>{filter}{protection}{validations}</worksheet>"#
    ))
}

/// One package part's preservation outcome.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct PreservationEntry {
    /// ZIP part name.
    pub part: String,
    /// Whether decompressed bytes equal the input part.
    pub byte_identical: bool,
    /// Why bytes changed, empty for preserved parts.
    pub reason: String,
}

/// Structured account of what an XLSX operation preserved or changed.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct PreservationLedger {
    /// One row for every package part, in package order.
    pub entries: Vec<PreservationEntry>,
}

/// One worksheet image placed using Excel's two-cell drawing anchor.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct XlsxImagePlacement {
    /// Zero-based data row (zero means Excel row 2, matching Glinda's templates).
    pub row_index: u32,
    /// Zero-based worksheet column.
    pub column_index: u32,
    /// PNG or JPEG bytes.
    pub bytes: Vec<u8>,
    /// `png`, `jpeg`, or `jpg`.
    pub extension: String,
}

/// Raw package facts needed by exact workbook inspection without leaking ZIP access to callers.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct XlsxPackageEvidence {
    /// Ordered non-directory package part names.
    pub parts: Vec<String>,
    /// DrawingML worksheet drawing parts.
    pub drawings: Vec<String>,
    /// Legacy VML drawing parts used by controls and comments.
    pub vml_drawings: Vec<String>,
    /// Form-control property parts.
    pub control_properties: Vec<String>,
    /// Table ranges from `xl/tables/*.xml` `@ref` attributes.
    pub table_refs: Vec<String>,
}

/// Per-sheet workbook facts used by constraint checks.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct XlsxSheetConstraints {
    /// Worksheet name from `workbook.xml`.
    pub name: String,
    /// Workbook sheet `@state`.
    pub visibility: SpreadsheetSheetVisibility,
    /// True when the worksheet contains `sheetProtection`.
    pub protected: bool,
    /// Number of `dataValidation` elements on the worksheet.
    pub data_validation_count: u32,
}

/// Workbook-level constraint facts parsed from the package XML.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct XlsxWorkbookConstraints {
    /// One row per workbook sheet, in workbook order.
    pub sheets: Vec<XlsxSheetConstraints>,
}

/// Compare 2 XLSX packages while allowing the named mutable parts.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct XlsxPackageComparison {
    /// True when every non-mutable source part remains and matches.
    pub passed: bool,
    /// Number of non-mutable parts compared.
    pub compared_part_count: u32,
    /// Present in both packages but different.
    pub mismatched_parts: Vec<String>,
    /// Source parts absent from the output.
    pub missing_parts: Vec<String>,
    /// Output parts absent from the source.
    pub extra_parts: Vec<String>,
}

/// Inspect package-level workbook structures used by exact production checks.
pub fn xlsx_package_evidence(bytes: &[u8]) -> Result<XlsxPackageEvidence, ConvertError> {
    let parts = archive_parts(bytes)?;
    Ok(XlsxPackageEvidence {
        drawings: parts
            .keys()
            .filter(|p| p.starts_with("xl/drawings/drawing") && p.ends_with(".xml"))
            .cloned()
            .collect(),
        vml_drawings: parts
            .keys()
            .filter(|p| p.starts_with("xl/drawings/") && p.ends_with(".vml"))
            .cloned()
            .collect(),
        control_properties: parts
            .keys()
            .filter(|p| p.starts_with("xl/ctrlProps/"))
            .cloned()
            .collect(),
        table_refs: parts
            .iter()
            .filter(|(name, _)| name.starts_with("xl/tables/") && name.ends_with(".xml"))
            .filter_map(|(_, xml)| table_ref(xml))
            .collect(),
        parts: parts.into_keys().collect(),
    })
}

fn table_ref(xml: &[u8]) -> Option<String> {
    let mut reader = Reader::from_reader(xml);
    reader.config_mut().trim_text(false);
    loop {
        match reader.read_event().ok()? {
            Event::Start(start) | Event::Empty(start) if start.name().as_ref() == b"table" => {
                return attribute(&start, b"ref").and_then(|value| String::from_utf8(value).ok());
            }
            Event::Eof => return None,
            _ => {}
        }
    }
}

/// Parse sheet visibility, protection and data-validation counts from package XML.
pub fn xlsx_inspect_workbook_constraints(
    bytes: &[u8],
) -> Result<XlsxWorkbookConstraints, ConvertError> {
    let parts = archive_parts(bytes)?;
    let workbook = parts
        .get("xl/workbook.xml")
        .ok_or_else(|| ConvertError::MissingPart { part: "xl/workbook.xml".into() })?;
    let rels = parts.get("xl/_rels/workbook.xml.rels");
    let targets = rels.map(|xml| workbook_rel_targets(xml)).unwrap_or_default();
    let mut sheets = Vec::new();
    let mut reader = Reader::from_reader(workbook.as_slice());
    reader.config_mut().trim_text(false);
    loop {
        match reader.read_event().map_err(xml_error)? {
            Event::Start(start) | Event::Empty(start) if start.name().as_ref() == b"sheet" => {
                let name = attribute(&start, b"name")
                    .and_then(|value| String::from_utf8(value).ok())
                    .ok_or_else(|| ConvertError::malformed("workbook sheet has no name"))?;
                let visibility = match attribute(&start, b"state").as_deref() {
                    Some(b"hidden") => SpreadsheetSheetVisibility::Hidden,
                    Some(b"veryHidden") => SpreadsheetSheetVisibility::VeryHidden,
                    Some(b"visible") | None => SpreadsheetSheetVisibility::Visible,
                    _ => SpreadsheetSheetVisibility::Unknown,
                };
                let rid = attribute(&start, b"r:id").or_else(|| attribute(&start, b"id"));
                let worksheet = rid
                    .and_then(|id| targets.get(id.as_slice()).cloned())
                    .and_then(|target| parts.get(&target));
                let (protected, data_validation_count) = worksheet
                    .map(|xml| sheet_constraint_flags(xml))
                    .transpose()?
                    .unwrap_or((false, 0));
                sheets.push(XlsxSheetConstraints {
                    name,
                    visibility,
                    protected,
                    data_validation_count,
                });
            }
            Event::Eof => break,
            _ => {}
        }
    }
    Ok(XlsxWorkbookConstraints { sheets })
}

/// One formula cell found by [`xlsx_inspect_formulas`].
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct XlsxFormulaInspection {
    /// Worksheet name.
    pub sheet: String,
    /// A1 address.
    pub address: String,
    /// Formula text without a leading `=`.
    pub formula: String,
}

/// List formula cells in an XLSX package, optionally limited to one sheet and
/// one A1 rectangle.
pub fn xlsx_inspect_formulas(
    bytes: &[u8],
    sheet_name: Option<&str>,
    range: Option<&str>,
    max_results: u32,
) -> Result<Vec<XlsxFormulaInspection>, ConvertError> {
    let parts = archive_parts(bytes)?;
    let workbook = parts
        .get("xl/workbook.xml")
        .ok_or_else(|| ConvertError::MissingPart { part: "xl/workbook.xml".into() })?;
    let rels = parts.get("xl/_rels/workbook.xml.rels");
    let targets = rels.map(|xml| workbook_rel_targets(xml)).unwrap_or_default();
    let span = match range {
        Some(address) => Some(parse_address_span(address)?),
        None => None,
    };
    let mut found = Vec::new();
    let mut reader = Reader::from_reader(workbook.as_slice());
    reader.config_mut().trim_text(false);
    loop {
        match reader.read_event().map_err(xml_error)? {
            Event::Start(start) | Event::Empty(start) if start.name().as_ref() == b"sheet" => {
                let name = attribute(&start, b"name")
                    .and_then(|value| String::from_utf8(value).ok())
                    .ok_or_else(|| ConvertError::malformed("workbook sheet has no name"))?;
                if sheet_name.is_some_and(|wanted| wanted != name) {
                    continue;
                }
                let rid = attribute(&start, b"r:id").or_else(|| attribute(&start, b"id"));
                let Some(part) = rid.and_then(|id| targets.get(id.as_slice()).cloned()) else {
                    continue;
                };
                let Some(xml) = parts.get(&part) else {
                    continue;
                };
                collect_sheet_formulas(xml, &name, span, max_results, &mut found)?;
                if max_results > 0 && found.len() as u32 >= max_results {
                    break;
                }
            }
            Event::Eof => break,
            _ => {}
        }
    }
    Ok(found)
}

fn parse_address_span(address: &str) -> Result<(u32, u32, u32, u32), ConvertError> {
    let cleaned = address.replace('$', "");
    let (first, last) = cleaned.split_once(':').unwrap_or((cleaned.as_str(), cleaned.as_str()));
    let (first_row, first_column) = parse_address(first)?;
    let (last_row, last_column) = parse_address(last)?;
    Ok((
        first_row.min(last_row),
        last_row.max(first_row),
        first_column.min(last_column),
        last_column.max(first_column),
    ))
}

fn collect_sheet_formulas(
    xml: &[u8],
    sheet: &str,
    span: Option<(u32, u32, u32, u32)>,
    max_results: u32,
    found: &mut Vec<XlsxFormulaInspection>,
) -> Result<(), ConvertError> {
    let mut reader = Reader::from_reader(xml);
    reader.config_mut().trim_text(false);
    let mut address = String::new();
    let mut in_formula = false;
    let mut formula = String::new();
    loop {
        match reader.read_event().map_err(xml_error)? {
            Event::Start(start) | Event::Empty(start) => match start.name().as_ref() {
                b"c" => {
                    address = attribute(&start, b"r")
                        .and_then(|value| String::from_utf8(value).ok())
                        .unwrap_or_default();
                }
                b"f" => {
                    in_formula = true;
                    formula.clear();
                }
                _ => {}
            },
            Event::Text(text) if in_formula => {
                formula.push_str(
                    &quick_xml::escape::unescape(&String::from_utf8_lossy(text.as_ref()))
                        .map(|value| value.into_owned())
                        .unwrap_or_default(),
                );
            }
            Event::End(end) if end.name().as_ref() == b"f" => {
                in_formula = false;
                if formula.is_empty() || address.is_empty() {
                    continue;
                }
                if let Some((first_row, last_row, first_column, last_column)) = span {
                    let (row, column) = parse_address(&address)?;
                    if row < first_row
                        || row > last_row
                        || column < first_column
                        || column > last_column
                    {
                        continue;
                    }
                }
                found.push(XlsxFormulaInspection {
                    sheet: sheet.to_string(),
                    address: address.clone(),
                    formula: formula.clone(),
                });
                if max_results > 0 && found.len() as u32 >= max_results {
                    return Ok(());
                }
            }
            Event::Eof => break,
            _ => {}
        }
    }
    Ok(())
}

fn workbook_rel_targets(xml: &[u8]) -> BTreeMap<Vec<u8>, String> {
    let mut reader = Reader::from_reader(xml);
    reader.config_mut().trim_text(false);
    let mut targets = BTreeMap::new();
    loop {
        match reader.read_event() {
            Ok(Event::Start(start) | Event::Empty(start))
                if start.name().as_ref() == b"Relationship" =>
            {
                if let (Some(id), Some(target)) =
                    (attribute(&start, b"Id"), attribute(&start, b"Target"))
                {
                    if let Ok(target) = String::from_utf8(target) {
                        let part = if let Some(rest) = target.strip_prefix('/') {
                            rest.to_string()
                        } else {
                            format!("xl/{target}")
                        };
                        targets.insert(id, part);
                    }
                }
            }
            Ok(Event::Eof) | Err(_) => break,
            _ => {}
        }
    }
    targets
}

fn sheet_constraint_flags(xml: &[u8]) -> Result<(bool, u32), ConvertError> {
    let mut reader = Reader::from_reader(xml);
    reader.config_mut().trim_text(false);
    let mut protected = false;
    let mut data_validation_count = 0;
    loop {
        match reader.read_event().map_err(xml_error)? {
            Event::Start(start) | Event::Empty(start) => match start.name().as_ref() {
                b"sheetProtection" => protected = true,
                b"dataValidation" => data_validation_count += 1,
                _ => {}
            },
            Event::Eof => break,
            _ => {}
        }
    }
    Ok((protected, data_validation_count))
}

/// Compare decompressed package parts, excluding explicitly mutable prefixes or exact names.
pub fn xlsx_compare_packages(
    source: &[u8],
    output: &[u8],
    mutable_parts: &[String],
) -> Result<XlsxPackageComparison, ConvertError> {
    let source = archive_parts(source)?;
    let output = archive_parts(output)?;
    let mutable =
        |name: &str| mutable_parts.iter().any(|item| name == item || name.starts_with(item));
    let mut compared_part_count = 0;
    let mut mismatched_parts = Vec::new();
    let mut missing_parts = Vec::new();
    for (name, before) in &source {
        if mutable(name) {
            continue;
        }
        match output.get(name) {
            Some(after) => {
                compared_part_count += 1;
                if after != before {
                    mismatched_parts.push(name.clone());
                }
            }
            None if name == "xl/calcChain.xml" => {}
            None => missing_parts.push(name.clone()),
        }
    }
    let extra_parts = output
        .keys()
        .filter(|name| !source.contains_key(*name) && !mutable(name))
        .cloned()
        .collect::<Vec<_>>();
    Ok(XlsxPackageComparison {
        passed: compared_part_count > 0
            && mismatched_parts.is_empty()
            && missing_parts.is_empty()
            && extra_parts.is_empty(),
        compared_part_count,
        mismatched_parts,
        missing_parts,
        extra_parts,
    })
}

/// Compare packages after a cell-level edit. Mutable payload prefixes stay inside AnyDoc.
pub fn xlsx_compare_cell_edit_packages(
    source: &[u8],
    output: &[u8],
) -> Result<XlsxPackageComparison, ConvertError> {
    let mutable = [
        "xl/worksheets/".to_string(),
        "xl/sharedStrings.xml".to_string(),
        "xl/styles.xml".to_string(),
        "xl/workbook.xml".to_string(),
        "xl/calcChain.xml".to_string(),
        "docProps/".to_string(),
    ];
    xlsx_compare_packages(source, output, &mutable)
}

/// Replace a worksheet's image anchors, creating its drawing relationship when absent.
pub fn xlsx_set_sheet_images(
    bytes: &[u8],
    sheet: &SourceLocator,
    placements: &[XlsxImagePlacement],
) -> Result<(Vec<u8>, PreservationLedger), ConvertError> {
    if sheet.format != "xlsx"
        || sheet.kind != SourceNodeKind::Sheet
        || !sheet.part.starts_with("xl/worksheets/")
    {
        return Err(ConvertError::Unsupported(
            "worksheet images require an XLSX sheet locator".into(),
        ));
    }
    if placements.is_empty() {
        return xlsx_noop(bytes);
    }
    for placement in placements {
        if !matches!(placement.extension.to_ascii_lowercase().as_str(), "png" | "jpeg" | "jpg")
            || placement.bytes.is_empty()
        {
            return Err(ConvertError::malformed("worksheet image must be non-empty PNG or JPEG"));
        }
    }
    let original = archive_parts(bytes)?;
    let base = sheet.part.trim_start_matches("xl/worksheets/").trim_end_matches(".xml");
    let sheet_rels_part = format!("xl/worksheets/_rels/{base}.xml.rels");
    let existing_drawing = original
        .get(&sheet_rels_part)
        .and_then(|value| std::str::from_utf8(value).ok())
        .and_then(drawing_relationship);
    let mut drawing_number = 1u32;
    while original.contains_key(&format!("xl/drawings/drawing{drawing_number}.xml")) {
        drawing_number += 1;
    }
    let (relationship_id, drawing_part) = existing_drawing.unwrap_or_else(|| {
        ("rIdAnydocDrawing".into(), format!("xl/drawings/drawing{drawing_number}.xml"))
    });
    if let Some(number) = drawing_part
        .strip_prefix("xl/drawings/drawing")
        .and_then(|value| value.strip_suffix(".xml"))
        .and_then(|value| value.parse().ok())
    {
        drawing_number = number;
    }
    let drawing_rels = format!("xl/drawings/_rels/drawing{drawing_number}.xml.rels");
    let mut media_number = 1u32;
    while original.keys().any(|p| p.starts_with(&format!("xl/media/image{media_number}."))) {
        media_number += 1;
    }
    let mut anchors = String::new();
    let mut relationships = String::new();
    let mut media_parts: Vec<String> = Vec::with_capacity(placements.len());
    for (index, placement) in placements.iter().enumerate() {
        let extension = placement.extension.to_ascii_lowercase();
        let extension = if extension == "jpg" { "jpeg".to_string() } else { extension };
        let image_number = media_number + index as u32;
        let relationship = format!("rId{}", index + 1);
        media_parts.push(format!("xl/media/image{image_number}.{extension}"));
        relationships.push_str(&format!(r#"<Relationship Id="{relationship}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/image{image_number}.{extension}"/>"#));
        let row = placement.row_index + 1;
        let col = placement.column_index;
        let margin = 114_300u32;
        let size = 1_428_750u32;
        anchors.push_str(&format!(r#"<xdr:twoCellAnchor editAs="oneCell"><xdr:from><xdr:col>{col}</xdr:col><xdr:colOff>{margin}</xdr:colOff><xdr:row>{row}</xdr:row><xdr:rowOff>{margin}</xdr:rowOff></xdr:from><xdr:to><xdr:col>{col}</xdr:col><xdr:colOff>{}</xdr:colOff><xdr:row>{row}</xdr:row><xdr:rowOff>{}</xdr:rowOff></xdr:to><xdr:pic><xdr:nvPicPr><xdr:cNvPr id="{}" name="Picture {}"/><xdr:cNvPicPr><a:picLocks noChangeAspect="1" noChangeArrowheads="1"/></xdr:cNvPicPr></xdr:nvPicPr><xdr:blipFill><a:blip xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:embed="{relationship}" cstate="print"/><a:srcRect/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill><xdr:spPr bwMode="auto"><a:xfrm><a:off x="0" y="0"/><a:ext cx="{size}" cy="{size}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></xdr:spPr></xdr:pic><xdr:clientData/></xdr:twoCellAnchor>"#, margin + size, margin + size, index + 2, index + 2));
    }
    let drawing_xml = format!(r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">{anchors}</xdr:wsDr>"#).into_bytes();
    let drawing_rels_xml = format!(r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">{relationships}</Relationships>"#).into_bytes();
    let is_new_drawing = !original.contains_key(&drawing_part);
    let sheet_xml = std::str::from_utf8(&original[&sheet.part])
        .map_err(|_| ConvertError::malformed("worksheet is not UTF-8 XML"))?;
    let sheet_changed = if is_new_drawing {
        insert_before(
            sheet_xml,
            "</worksheet>",
            &format!(
                r#"<drawing xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="{relationship_id}"/>"#
            ),
        )?
    } else {
        sheet_xml.to_string()
    };
    let sheet_rels_changed = if !is_new_drawing {
        std::str::from_utf8(&original[&sheet_rels_part])
            .map_err(|_| ConvertError::malformed("worksheet relationships are not UTF-8 XML"))?
            .to_string()
    } else if let Some(value) = original.get(&sheet_rels_part) {
        insert_before(
            std::str::from_utf8(value).map_err(|_| {
                ConvertError::malformed("worksheet relationships are not UTF-8 XML")
            })?,
            "</Relationships>",
            &format!(
                r#"<Relationship Id="{relationship_id}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing{drawing_number}.xml"/>"#
            ),
        )?
    } else {
        format!(
            r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="{relationship_id}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing{drawing_number}.xml"/></Relationships>"#
        )
    };
    // Everything this operation writes is accumulated first, then committed in one
    // archive pass. Never re-round-trip the package once per image.
    let mut replacements: BTreeMap<&str, &[u8]> =
        BTreeMap::from([(sheet.part.as_str(), sheet_changed.as_bytes())]);
    if !is_new_drawing {
        replacements.insert(drawing_part.as_str(), drawing_xml.as_slice());
        if original.contains_key(&drawing_rels) {
            replacements.insert(drawing_rels.as_str(), drawing_rels_xml.as_slice());
        }
    }
    let mut additions: Vec<(&str, &[u8])> = Vec::with_capacity(placements.len() + 3);
    if original.contains_key(&sheet_rels_part) {
        replacements.insert(sheet_rels_part.as_str(), sheet_rels_changed.as_bytes());
    } else {
        additions.push((sheet_rels_part.as_str(), sheet_rels_changed.as_bytes()));
    }
    for (name, placement) in media_parts.iter().zip(placements) {
        additions.push((name.as_str(), placement.bytes.as_slice()));
    }
    let content_types_changed = if is_new_drawing {
        additions.push((drawing_part.as_str(), drawing_xml.as_slice()));
        additions.push((drawing_rels.as_str(), drawing_rels_xml.as_slice()));
        let content_types = std::str::from_utf8(&original["[Content_Types].xml"])
            .map_err(|_| ConvertError::malformed("content types are not UTF-8 XML"))?;
        let mut overrides = format!(
            r#"<Override PartName="/{drawing_part}" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/>"#
        );
        for extension in placements
            .iter()
            .map(|p| p.extension.to_ascii_lowercase())
            .collect::<std::collections::BTreeSet<_>>()
        {
            let extension = if extension == "jpg" { "jpeg" } else { extension.as_str() };
            if !content_types.contains(&format!(r#"Extension="{extension}""#)) {
                let mime = if extension == "png" { "image/png" } else { "image/jpeg" };
                overrides.push_str(&format!(
                    r#"<Default Extension="{extension}" ContentType="{mime}"/>"#
                ));
            }
        }
        Some(insert_before(content_types, "</Types>", &overrides)?)
    } else {
        if !original.contains_key(&drawing_rels) {
            additions.push((drawing_rels.as_str(), drawing_rels_xml.as_slice()));
        }
        None
    };
    if let Some(changed) = &content_types_changed {
        replacements.insert("[Content_Types].xml", changed.as_bytes());
    }
    let current = commit_archive_raw(bytes, &replacements, &additions)?;
    let names: Vec<String> = original.keys().cloned().collect();
    let mut ledger =
        commit_ledger(&names, &original, &replacements, &additions, "worksheet image creation");
    ledger.entries.sort_by(|left, right| left.part.cmp(&right.part));
    Ok((current, ledger))
}

fn drawing_relationship(xml: &str) -> Option<(String, String)> {
    for tail in xml.match_indices("<Relationship").map(|(index, _)| &xml[index..]) {
        let tag = tail.get(..tail.find('>')? + 1)?;
        if !tag.contains("/drawing\"") {
            continue;
        }
        let attribute = |name: &str| {
            let start = tag.find(&format!(r#"{name}=""#))? + name.len() + 2;
            let end = start + tag[start..].find('"')?;
            Some(tag[start..end].to_string())
        };
        let id = attribute("Id")?;
        let target = attribute("Target")?;
        let part = if target.starts_with("/") {
            target.trim_start_matches('/').to_string()
        } else {
            format!("xl/{}", target.trim_start_matches("../"))
        };
        return Some((id, part));
    }
    None
}

impl PreservationLedger {
    /// True when every package part is byte-identical.
    pub fn is_byte_identical(&self) -> bool {
        self.entries.iter().all(|entry| entry.byte_identical)
    }
}

/// Validate that a no-op returns the exact original bytes and a complete ledger.
pub fn xlsx_noop(bytes: &[u8]) -> Result<(Vec<u8>, PreservationLedger), ConvertError> {
    let entries = archive_parts(bytes)?
        .into_keys()
        .map(|part| PreservationEntry { part, byte_identical: true, reason: String::new() })
        .collect();
    Ok((bytes.to_vec(), PreservationLedger { entries }))
}

/// Apply one safe XLSX cell edit using a locator returned by `to_document_with_source`.
pub fn xlsx_edit_cell(
    bytes: &[u8],
    locator: &SourceLocator,
    edit: XlsxCellEdit,
) -> Result<(Vec<u8>, PreservationLedger), ConvertError> {
    if locator.format != "xlsx" || locator.kind != SourceNodeKind::Cell {
        return Err(ConvertError::Unsupported(
            "spreadsheet writing is available only for reader-produced XLSX cell locators".into(),
        ));
    }
    let address = locator
        .native_id
        .as_deref()
        .ok_or_else(|| ConvertError::malformed("XLSX cell locator has no A1 address"))?;
    if !locator.part.starts_with("xl/worksheets/") {
        return Err(ConvertError::malformed("XLSX cell locator has no worksheet part"));
    }
    let original = archive_parts(bytes)?;
    let worksheet = original
        .get(&locator.part)
        .ok_or_else(|| ConvertError::MissingPart { part: locator.part.clone() })?;
    let changed = rewrite_cell(worksheet, address, &edit, false)?;
    write_changed_part(bytes, &original, &locator.part, &changed, "addressed worksheet edit")
}

/// Set or create a cell by A1 address within a reader-produced worksheet locator.
///
/// This is the creation form used by template population: the sheet identity still
/// comes from the reader, while the new cell address is an explicit mutation input.
pub fn xlsx_edit_cell_at(
    bytes: &[u8],
    sheet: &SourceLocator,
    address: &str,
    edit: XlsxCellEdit,
) -> Result<(Vec<u8>, PreservationLedger), ConvertError> {
    if sheet.format != "xlsx"
        || sheet.kind != SourceNodeKind::Sheet
        || !sheet.part.starts_with("xl/worksheets/")
    {
        return Err(ConvertError::Unsupported(
            "cell creation requires a reader-produced XLSX sheet locator".into(),
        ));
    }
    parse_address(address)?;
    let original = archive_parts(bytes)?;
    let worksheet = original
        .get(&sheet.part)
        .ok_or_else(|| ConvertError::MissingPart { part: sheet.part.clone() })?;
    let changed = rewrite_cell(worksheet, address, &edit, true)?;
    write_changed_part(bytes, &original, &sheet.part, &changed, "addressed worksheet edit")
}

/// Resize a reader-produced XLSX table without rebuilding its worksheet.
pub fn xlsx_resize_table(
    bytes: &[u8],
    table: &SourceLocator,
    reference: &str,
) -> Result<(Vec<u8>, PreservationLedger), ConvertError> {
    if table.format != "xlsx"
        || table.kind != SourceNodeKind::Table
        || !table.part.starts_with("xl/tables/")
    {
        return Err(ConvertError::Unsupported(
            "table resize requires a reader-produced XLSX table locator".into(),
        ));
    }
    let (start, end) = reference
        .split_once(':')
        .ok_or_else(|| ConvertError::malformed("XLSX table reference must be a range"))?;
    parse_address(start)?;
    parse_address(end)?;
    let original = archive_parts(bytes)?;
    let xml = original
        .get(&table.part)
        .ok_or_else(|| ConvertError::MissingPart { part: table.part.clone() })?;
    let changed = rewrite_table_reference(xml, reference)?;
    write_changed_part(bytes, &original, &table.part, &changed, "addressed table resize")
}

/// Ensure a table contains the requested number of data rows by cloning its template row.
/// Styles, formulas and other cell children are retained; values are cleared unless a formula exists.
pub fn xlsx_ensure_table_rows(
    bytes: &[u8],
    sheet: &SourceLocator,
    table: &SourceLocator,
    template_row: u32,
    row_count: u32,
) -> Result<(Vec<u8>, PreservationLedger), ConvertError> {
    if row_count == 0 {
        return Err(ConvertError::malformed("XLSX table row count must be positive"));
    }
    if sheet.format != "xlsx" || sheet.kind != SourceNodeKind::Sheet {
        return Err(ConvertError::Unsupported(
            "table growth requires an XLSX sheet locator".into(),
        ));
    }
    if table.format != "xlsx" || table.kind != SourceNodeKind::Table {
        return Err(ConvertError::Unsupported(
            "table growth requires an XLSX table locator".into(),
        ));
    }
    let original = archive_parts(bytes)?;
    let table_xml = original
        .get(&table.part)
        .ok_or_else(|| ConvertError::MissingPart { part: table.part.clone() })?;
    let reference = table_reference(table_xml)?;
    let (start, end) = reference
        .split_once(':')
        .ok_or_else(|| ConvertError::malformed("table has invalid range"))?;
    let (header_row, start_column) = parse_address(start)?;
    let (current_end_row, end_column) = parse_address(end)?;
    if template_row <= header_row || template_row > current_end_row {
        return Err(ConvertError::malformed("template row is outside the table data range"));
    }
    let last_row = template_row
        .checked_add(row_count - 1)
        .ok_or_else(|| ConvertError::malformed("table row count overflow"))?;
    if last_row > 1_048_576 {
        return Err(ConvertError::malformed("table exceeds worksheet row limit"));
    }
    let worksheet = original
        .get(&sheet.part)
        .ok_or_else(|| ConvertError::MissingPart { part: sheet.part.clone() })?;
    let changed_sheet = clone_template_rows(worksheet, template_row, last_row)?;
    let end_address =
        format!("{}{}", column_name((end_column - 1) as usize), current_end_row.max(last_row));
    let new_reference =
        format!("{}{}:{end_address}", column_name((start_column - 1) as usize), header_row);
    let changed_table = rewrite_table_reference_with_filter(table_xml, &new_reference)?;
    let replacements: BTreeMap<&str, &[u8]> = BTreeMap::from([
        (sheet.part.as_str(), changed_sheet.as_slice()),
        (table.part.as_str(), changed_table.as_slice()),
    ]);
    let output = commit_archive_raw(bytes, &replacements, &[])?;
    let names: Vec<String> = original.keys().cloned().collect();
    let ledger = commit_ledger(&names, &original, &replacements, &[], "table row expansion");
    Ok((output, ledger))
}

fn table_reference(xml: &[u8]) -> Result<String, ConvertError> {
    let mut reader = Reader::from_reader(xml);
    loop {
        match reader.read_event().map_err(xml_error)? {
            Event::Start(start) | Event::Empty(start) if start.name().as_ref() == b"table" => {
                return attribute(&start, b"ref")
                    .and_then(|value| String::from_utf8(value).ok())
                    .ok_or_else(|| ConvertError::malformed("XLSX table has no reference"));
            }
            Event::Eof => return Err(ConvertError::malformed("XLSX table has no table root")),
            _ => {}
        }
    }
}

fn clone_template_rows(
    xml: &[u8],
    template_row: u32,
    last_row: u32,
) -> Result<Vec<u8>, ConvertError> {
    let mut reader = Reader::from_reader(xml);
    reader.config_mut().trim_text(false);
    let mut writer = Writer::new(Vec::new());
    let mut template = None;
    loop {
        match reader.read_event().map_err(xml_error)? {
            Event::Start(start)
                if start.name().as_ref() == b"row"
                    && attribute(&start, b"r").as_deref()
                        == Some(template_row.to_string().as_bytes()) =>
            {
                let mut row_writer = Writer::new(Vec::new());
                row_writer.write_event(Event::Start(start.clone().into_owned()))?;
                writer.write_event(Event::Start(start.into_owned()))?;
                let mut depth = 1usize;
                while depth > 0 {
                    let event = reader.read_event().map_err(xml_error)?.into_owned();
                    match &event {
                        Event::Start(_) => depth += 1,
                        Event::End(_) => depth -= 1,
                        _ => {}
                    }
                    row_writer.write_event(event.clone())?;
                    writer.write_event(event)?;
                }
                template = Some(row_writer.into_inner());
            }
            Event::End(end) if end.name().as_ref() == b"sheetData" => {
                let template = template
                    .as_ref()
                    .ok_or_else(|| ConvertError::malformed("template table row is missing"))?;
                for row in template_row + 1..=last_row {
                    writer.get_mut().write_all(&rewrite_cloned_row(
                        template,
                        template_row,
                        row,
                    )?)?;
                }
                writer.write_event(Event::End(end.into_owned()))?;
            }
            Event::Eof => break,
            event => writer.write_event(event.into_owned())?,
        }
    }
    Ok(writer.into_inner())
}

fn rewrite_cloned_row(
    xml: &[u8],
    source_row: u32,
    target_row: u32,
) -> Result<Vec<u8>, ConvertError> {
    let mut reader = Reader::from_reader(xml);
    reader.config_mut().trim_text(false);
    let mut writer = Writer::new(Vec::new());
    loop {
        match reader.read_event().map_err(xml_error)? {
            Event::Start(start) if start.name().as_ref() == b"row" => {
                writer.write_event(Event::Start(rewrite_reference_attr(
                    &start,
                    b"r",
                    &target_row.to_string(),
                )))?;
            }
            Event::Start(start) if start.name().as_ref() == b"c" => {
                let old = attribute(&start, b"r")
                    .and_then(|v| String::from_utf8(v).ok())
                    .unwrap_or_default();
                let column = old.trim_end_matches(|c: char| c.is_ascii_digit());
                writer.write_event(Event::Start(rewrite_reference_attr(
                    &start,
                    b"r",
                    &format!("{column}{target_row}"),
                )))?;
            }
            Event::Empty(start) if start.name().as_ref() == b"c" => {
                let old = attribute(&start, b"r")
                    .and_then(|v| String::from_utf8(v).ok())
                    .unwrap_or_default();
                let column = old.trim_end_matches(|c: char| c.is_ascii_digit());
                writer.write_event(Event::Empty(rewrite_reference_attr(
                    &start,
                    b"r",
                    &format!("{column}{target_row}"),
                )))?;
            }
            Event::Start(start) if matches!(start.name().as_ref(), b"v" | b"is") => {
                let mut depth = 1usize;
                while depth > 0 {
                    match reader.read_event().map_err(xml_error)? {
                        Event::Start(_) => depth += 1,
                        Event::End(_) => depth -= 1,
                        Event::Eof => {
                            return Err(ConvertError::malformed("unterminated XLSX cell value"));
                        }
                        _ => {}
                    }
                }
            }
            Event::Eof => break,
            event => writer.write_event(event.into_owned())?,
        }
    }
    let _ = source_row;
    Ok(writer.into_inner())
}

pub(crate) fn rewrite_reference_attr(
    start: &BytesStart<'_>,
    name: &[u8],
    value: &str,
) -> BytesStart<'static> {
    let mut replacement =
        BytesStart::new(String::from_utf8_lossy(start.name().as_ref()).into_owned());
    for attr in start.attributes().flatten() {
        if attr.key.as_ref() != name {
            replacement.push_attribute(attr);
        }
    }
    replacement.push_attribute((std::str::from_utf8(name).unwrap_or("r"), value));
    replacement
}

fn rewrite_table_reference_with_filter(
    xml: &[u8],
    reference: &str,
) -> Result<Vec<u8>, ConvertError> {
    let mut reader = Reader::from_reader(xml);
    reader.config_mut().trim_text(false);
    let mut writer = Writer::new(Vec::new());
    loop {
        match reader.read_event().map_err(xml_error)? {
            Event::Start(start) if matches!(start.name().as_ref(), b"table" | b"autoFilter") => {
                writer
                    .write_event(Event::Start(rewrite_reference_attr(&start, b"ref", reference)))?
            }
            Event::Empty(start) if matches!(start.name().as_ref(), b"table" | b"autoFilter") => {
                writer
                    .write_event(Event::Empty(rewrite_reference_attr(&start, b"ref", reference)))?
            }
            Event::Eof => break,
            event => writer.write_event(event.into_owned())?,
        }
    }
    Ok(writer.into_inner())
}

/// Edit a worksheet cell inside an XLSX package embedded in a PPTX part.
pub fn pptx_edit_embedded_xlsx_cell_at(
    bytes: &[u8],
    embedded: &SourceLocator,
    sheet_name: &str,
    address: &str,
    edit: XlsxCellEdit,
) -> Result<(Vec<u8>, PreservationLedger), ConvertError> {
    if embedded.format != "pptx"
        || embedded.kind != SourceNodeKind::PackagePart
        || !embedded.part.starts_with("ppt/embeddings/")
    {
        return Err(ConvertError::Unsupported(
            "nested workbook edit requires a reader-produced PPTX embedding locator".into(),
        ));
    }
    let original = archive_parts(bytes)?;
    let workbook = original
        .get(&embedded.part)
        .ok_or_else(|| ConvertError::MissingPart { part: embedded.part.clone() })?;
    let parsed = crate::formats::parse_with_source(workbook, crate::Format::Excel)?;
    let sheet = parsed
        .source
        .nodes
        .iter()
        .find(|node| {
            node.locator.kind == SourceNodeKind::Sheet
                && node.locator.native_name.as_deref() == Some(sheet_name)
        })
        .ok_or_else(|| {
            ConvertError::malformed(format!("embedded workbook has no sheet {sheet_name}"))
        })?;
    let (changed, _) = xlsx_edit_cell_at(workbook, &sheet.locator, address, edit)?;
    write_changed_part(
        bytes,
        &original,
        &embedded.part,
        &changed,
        "addressed embedded workbook edit",
    )
}

pub(crate) fn write_changed_part(
    bytes: &[u8],
    original: &BTreeMap<String, Vec<u8>>,
    part: &str,
    changed: &[u8],
    reason: &str,
) -> Result<(Vec<u8>, PreservationLedger), ConvertError> {
    let replacements: BTreeMap<&str, &[u8]> = BTreeMap::from([(part, changed)]);
    let output = commit_archive_raw(bytes, &replacements, &[])?;
    let entries = original
        .iter()
        .map(|(name, before)| {
            let identical = name != part || before.as_slice() == changed;
            PreservationEntry {
                part: name.clone(),
                byte_identical: identical,
                reason: if identical { String::new() } else { reason.into() },
            }
        })
        .collect();
    Ok((output, PreservationLedger { entries }))
}

pub(crate) fn archive_parts(bytes: &[u8]) -> Result<BTreeMap<String, Vec<u8>>, ConvertError> {
    let mut archive = zip::ZipArchive::new(Cursor::new(bytes)).map_err(|error| {
        ConvertError::malformed(format!("not a readable XLSX archive: {error}"))
    })?;
    let mut parts = BTreeMap::new();
    for index in 0..archive.len() {
        let mut file = archive.by_index(index).map_err(zip_error)?;
        if file.is_dir() {
            continue;
        }
        let mut part = Vec::new();
        file.read_to_end(&mut part)?;
        parts.insert(file.name().to_string(), part);
    }
    Ok(parts)
}

fn rewrite_cell(
    xml: &[u8],
    address: &str,
    edit: &XlsxCellEdit,
    allow_insert: bool,
) -> Result<Vec<u8>, ConvertError> {
    let (target_row, target_col) = parse_address(address)?;
    let inherited_style = worksheet_column_style(xml, target_col)?;
    let mut reader = Reader::from_reader(xml);
    reader.config_mut().trim_text(false);
    let mut writer = Writer::new(Vec::new());
    let mut found = false;
    let mut in_sheet_data = false;
    let mut current_row = None;
    loop {
        match reader.read_event().map_err(xml_error)? {
            Event::Start(start) if start.name().as_ref() == b"sheetData" => {
                in_sheet_data = true;
                writer.write_event(Event::Start(start.into_owned()))?;
            }
            Event::Empty(start) if start.name().as_ref() == b"sheetData" && allow_insert => {
                writer.write_event(Event::Start(start.to_owned()))?;
                write_new_row(&mut writer, address, target_row, edit, inherited_style.as_deref())?;
                writer.write_event(Event::End(BytesEnd::new("sheetData")))?;
                found = true;
            }
            Event::Start(start) if in_sheet_data && start.name().as_ref() == b"row" => {
                let row = attribute(&start, b"r")
                    .and_then(|value| std::str::from_utf8(&value).ok()?.parse().ok())
                    .unwrap_or(0);
                if allow_insert && !found && row > target_row {
                    write_new_row(
                        &mut writer,
                        address,
                        target_row,
                        edit,
                        inherited_style.as_deref(),
                    )?;
                    found = true;
                }
                current_row = Some(row);
                writer.write_event(Event::Start(start.into_owned()))?;
            }
            Event::Start(start)
                if start.name().as_ref() == b"c"
                    && attribute(&start, b"r").as_deref() == Some(address.as_bytes()) =>
            {
                found = true;
                let mut depth = 1usize;
                while depth > 0 {
                    match reader.read_event().map_err(xml_error)? {
                        Event::Start(_) => depth += 1,
                        Event::End(_) => depth -= 1,
                        Event::Eof => {
                            return Err(ConvertError::malformed("unterminated XLSX cell"));
                        }
                        _ => {}
                    }
                }
                write_cell(&mut writer, &start, address, edit)?;
            }
            Event::Start(start)
                if allow_insert
                    && !found
                    && current_row == Some(target_row)
                    && start.name().as_ref() == b"c"
                    && attribute(&start, b"r")
                        .and_then(|value| std::str::from_utf8(&value).ok()?.parse::<String>().ok())
                        .and_then(|value| parse_address(&value).ok())
                        .is_some_and(|(_, column)| column > target_col) =>
            {
                write_new_cell(&mut writer, address, edit, inherited_style.as_deref())?;
                found = true;
                writer.write_event(Event::Start(start.into_owned()))?;
            }
            Event::Empty(start)
                if start.name().as_ref() == b"c"
                    && attribute(&start, b"r").as_deref() == Some(address.as_bytes()) =>
            {
                found = true;
                write_cell(&mut writer, &start, address, edit)?;
            }
            Event::End(end) if end.name().as_ref() == b"row" => {
                if allow_insert && !found && current_row == Some(target_row) {
                    write_new_cell(&mut writer, address, edit, inherited_style.as_deref())?;
                    found = true;
                }
                current_row = None;
                writer.write_event(Event::End(end.into_owned()))?;
            }
            Event::End(end) if end.name().as_ref() == b"sheetData" => {
                if allow_insert && !found {
                    write_new_row(
                        &mut writer,
                        address,
                        target_row,
                        edit,
                        inherited_style.as_deref(),
                    )?;
                    found = true;
                }
                in_sheet_data = false;
                writer.write_event(Event::End(end.into_owned()))?;
            }
            Event::Eof => break,
            event => writer.write_event(event.into_owned())?,
        }
    }
    if !found {
        return Err(ConvertError::malformed(format!("XLSX cell {address} is not present")));
    }
    Ok(writer.into_inner())
}

fn write_new_row(
    writer: &mut Writer<Vec<u8>>,
    address: &str,
    row: u32,
    edit: &XlsxCellEdit,
    style: Option<&str>,
) -> Result<(), ConvertError> {
    let mut start = BytesStart::new("row");
    let row_text = row.to_string();
    start.push_attribute(("r", row_text.as_str()));
    writer.write_event(Event::Start(start))?;
    write_new_cell(writer, address, edit, style)?;
    writer.write_event(Event::End(BytesEnd::new("row")))?;
    Ok(())
}

fn write_new_cell(
    writer: &mut Writer<Vec<u8>>,
    address: &str,
    edit: &XlsxCellEdit,
    style: Option<&str>,
) -> Result<(), ConvertError> {
    let mut start = BytesStart::new("c");
    start.push_attribute(("r", address));
    if let Some(style) = style {
        start.push_attribute(("s", style));
    }
    write_cell(writer, &start, address, edit)
}

fn worksheet_column_style(xml: &[u8], target_column: u32) -> Result<Option<String>, ConvertError> {
    let mut reader = Reader::from_reader(xml);
    loop {
        match reader.read_event().map_err(xml_error)? {
            Event::Start(start) | Event::Empty(start) if start.name().as_ref() == b"col" => {
                let min = attribute(&start, b"min")
                    .and_then(|value| std::str::from_utf8(&value).ok()?.parse::<u32>().ok());
                let max = attribute(&start, b"max")
                    .and_then(|value| std::str::from_utf8(&value).ok()?.parse::<u32>().ok());
                if min.is_some_and(|min| min <= target_column)
                    && max.is_some_and(|max| target_column <= max)
                {
                    return Ok(
                        attribute(&start, b"style").and_then(|value| String::from_utf8(value).ok())
                    );
                }
            }
            Event::Start(start) if start.name().as_ref() == b"sheetData" => return Ok(None),
            Event::Eof => return Ok(None),
            _ => {}
        }
    }
}

pub(crate) fn parse_address(address: &str) -> Result<(u32, u32), ConvertError> {
    let split = address
        .find(|character: char| character.is_ascii_digit())
        .ok_or_else(|| ConvertError::malformed("invalid XLSX cell address"))?;
    let (letters, digits) = address.split_at(split);
    if letters.is_empty()
        || digits.is_empty()
        || !letters.chars().all(|c| c.is_ascii_alphabetic())
        || !digits.chars().all(|c| c.is_ascii_digit())
    {
        return Err(ConvertError::malformed("invalid XLSX cell address"));
    }
    let row: u32 = digits.parse().map_err(|_| ConvertError::malformed("invalid XLSX cell row"))?;
    let mut column = 0u32;
    for letter in letters.bytes() {
        column = column
            .checked_mul(26)
            .and_then(|value| value.checked_add((letter.to_ascii_uppercase() - b'A' + 1) as u32))
            .ok_or_else(|| ConvertError::malformed("invalid XLSX cell column"))?;
    }
    if row == 0 || column == 0 || row > 1_048_576 || column > 16_384 {
        return Err(ConvertError::malformed("XLSX cell address is outside worksheet limits"));
    }
    Ok((row, column))
}

fn rewrite_table_reference(xml: &[u8], reference: &str) -> Result<Vec<u8>, ConvertError> {
    let mut reader = Reader::from_reader(xml);
    reader.config_mut().trim_text(false);
    let mut writer = Writer::new(Vec::new());
    let mut found = false;
    loop {
        match reader.read_event().map_err(xml_error)? {
            Event::Start(start) if start.name().as_ref() == b"table" => {
                let mut replacement = BytesStart::new("table");
                for attr in start.attributes().flatten() {
                    if attr.key.as_ref() != b"ref" {
                        replacement.push_attribute(attr);
                    }
                }
                replacement.push_attribute(("ref", reference));
                writer.write_event(Event::Start(replacement))?;
                found = true;
            }
            Event::Empty(start) if start.name().as_ref() == b"table" => {
                let mut replacement = BytesStart::new("table");
                for attr in start.attributes().flatten() {
                    if attr.key.as_ref() != b"ref" {
                        replacement.push_attribute(attr);
                    }
                }
                replacement.push_attribute(("ref", reference));
                writer.write_event(Event::Empty(replacement))?;
                found = true;
            }
            Event::Eof => break,
            event => writer.write_event(event.into_owned())?,
        }
    }
    if !found {
        return Err(ConvertError::malformed("XLSX table part has no table root"));
    }
    Ok(writer.into_inner())
}

pub(crate) fn write_cell(
    writer: &mut Writer<Vec<u8>>,
    original: &BytesStart<'_>,
    address: &str,
    edit: &XlsxCellEdit,
) -> Result<(), ConvertError> {
    let mut cell = BytesStart::new("c");
    for attr in original.attributes().flatten() {
        if attr.key.as_ref() != b"t" {
            cell.push_attribute(attr);
        }
    }
    if attribute(original, b"r").is_none() {
        cell.push_attribute(("r", address));
    }
    match edit {
        XlsxCellEdit::SetValue(XlsxValue::String(value)) => {
            cell.push_attribute(("t", "inlineStr"));
            writer.write_event(Event::Start(cell))?;
            writer.write_event(Event::Start(BytesStart::new("is")))?;
            let mut text = BytesStart::new("t");
            if value.starts_with(char::is_whitespace) || value.ends_with(char::is_whitespace) {
                text.push_attribute(("xml:space", "preserve"));
            }
            writer.write_event(Event::Start(text))?;
            writer.write_event(Event::Text(BytesText::new(value)))?;
            writer.write_event(Event::End(BytesEnd::new("t")))?;
            writer.write_event(Event::End(BytesEnd::new("is")))?;
        }
        XlsxCellEdit::SetValue(XlsxValue::Number(value)) => {
            writer.write_event(Event::Start(cell))?;
            write_text_element(writer, "v", &value.to_string())?;
        }
        XlsxCellEdit::SetValue(XlsxValue::Boolean(value)) => {
            cell.push_attribute(("t", "b"));
            writer.write_event(Event::Start(cell))?;
            write_text_element(writer, "v", if *value { "1" } else { "0" })?;
        }
        XlsxCellEdit::SetValue(XlsxValue::RichText(runs)) => {
            validate_rich_text_runs(runs)?;
            cell.push_attribute(("t", "inlineStr"));
            writer.write_event(Event::Start(cell))?;
            writer.write_event(Event::Start(BytesStart::new("is")))?;
            for run in runs {
                writer.write_event(Event::Start(BytesStart::new("r")))?;
                if let Some(color) = &run.font_color {
                    writer.write_event(Event::Start(BytesStart::new("rPr")))?;
                    let mut color_element = BytesStart::new("color");
                    color_element.push_attribute(("rgb", color.as_str()));
                    writer.write_event(Event::Empty(color_element))?;
                    writer.write_event(Event::End(BytesEnd::new("rPr")))?;
                }
                let mut text = BytesStart::new("t");
                if run.text.starts_with(char::is_whitespace)
                    || run.text.ends_with(char::is_whitespace)
                {
                    text.push_attribute(("xml:space", "preserve"));
                }
                writer.write_event(Event::Start(text))?;
                writer.write_event(Event::Text(BytesText::new(&run.text)))?;
                writer.write_event(Event::End(BytesEnd::new("t")))?;
                writer.write_event(Event::End(BytesEnd::new("r")))?;
            }
            writer.write_event(Event::End(BytesEnd::new("is")))?;
        }
        XlsxCellEdit::SetFormula(formula) => {
            writer.write_event(Event::Start(cell))?;
            write_text_element(writer, "f", formula)?;
        }
        XlsxCellEdit::SetDataTable { range, row_input, column_input } => {
            let two_d = !row_input.is_empty() && !column_input.is_empty();
            let dtr = if !row_input.is_empty() && column_input.is_empty() { "1" } else { "0" };
            let mut formula = BytesStart::new("f");
            formula.push_attribute(("t", "dataTable"));
            formula.push_attribute(("ref", range.as_str()));
            formula.push_attribute(("dt2D", if two_d { "1" } else { "0" }));
            formula.push_attribute(("dtr", dtr));
            if !column_input.is_empty() {
                formula.push_attribute(("r1", column_input.as_str()));
            }
            if !row_input.is_empty() {
                formula.push_attribute(("r2", row_input.as_str()));
            }
            writer.write_event(Event::Start(cell))?;
            writer.write_event(Event::Empty(formula))?;
        }
        XlsxCellEdit::Clear => writer.write_event(Event::Start(cell))?,
    }
    writer.write_event(Event::End(BytesEnd::new("c")))?;
    Ok(())
}

fn validate_rich_text_runs(runs: &[XlsxRichTextRun]) -> Result<(), ConvertError> {
    if runs.is_empty() {
        return Err(ConvertError::malformed("XLSX rich text requires at least one run"));
    }
    for run in runs {
        if let Some(color) = &run.font_color
            && (color.len() != 8 || !color.bytes().all(|byte| byte.is_ascii_hexdigit()))
        {
            return Err(ConvertError::malformed("XLSX rich-text font colour must be 8-digit ARGB"));
        }
    }
    Ok(())
}

pub(crate) fn write_text_element(
    writer: &mut Writer<Vec<u8>>,
    name: &str,
    text: &str,
) -> Result<(), ConvertError> {
    writer.write_event(Event::Start(BytesStart::new(name)))?;
    writer.write_event(Event::Text(BytesText::new(text)))?;
    writer.write_event(Event::End(BytesEnd::new(name)))?;
    Ok(())
}

pub(crate) fn attribute(start: &BytesStart<'_>, name: &[u8]) -> Option<Vec<u8>> {
    start
        .attributes()
        .flatten()
        .find(|attr| attr.key.as_ref() == name)
        .map(|attr| attr.value.into_owned())
}

pub(crate) fn zip_error(error: zip::result::ZipError) -> ConvertError {
    ConvertError::malformed(format!("cannot write XLSX archive: {error}"))
}

#[cfg(test)]
mod glinda_special_tests {
    use super::*;

    fn workbook() -> Vec<u8> {
        xlsx_build(&XlsxBuildWorkbook {
            sheets: vec![XlsxBuildSheet { name: "Glossary".into(), ..Default::default() }],
            styles: vec![],
        })
        .unwrap()
    }

    fn sheet(bytes: &[u8]) -> SourceLocator {
        crate::formats::parse_with_source(bytes, crate::Format::Excel)
            .unwrap()
            .source
            .nodes
            .into_iter()
            .find(|node| node.locator.kind == SourceNodeKind::Sheet)
            .unwrap()
            .locator
    }

    #[test]
    fn worksheet_image_creation_has_native_drawing_media_and_preservation_evidence() {
        let input = workbook();
        let (output, ledger) = xlsx_set_sheet_images(
            &input,
            &sheet(&input),
            &[XlsxImagePlacement {
                row_index: 0,
                column_index: 2,
                bytes: b"png-payload".to_vec(),
                extension: "png".into(),
            }],
        )
        .unwrap();
        let evidence = xlsx_package_evidence(&output).unwrap();
        assert_eq!(evidence.drawings, vec!["xl/drawings/drawing1.xml"]);
        assert!(evidence.parts.iter().any(|part| part == "xl/media/image1.png"));
        assert!(
            ledger
                .entries
                .iter()
                .any(|entry| entry.part == "xl/worksheets/sheet1.xml" && !entry.byte_identical)
        );
        let parts = archive_parts(&output).unwrap();
        let drawing = std::str::from_utf8(&parts["xl/drawings/drawing1.xml"]).unwrap();
        assert!(drawing.contains("<xdr:row>1</xdr:row>"));
        assert!(drawing.contains("<xdr:col>2</xdr:col>"));
        let (replaced, _) = xlsx_set_sheet_images(
            &output,
            &sheet(&output),
            &[XlsxImagePlacement {
                row_index: 3,
                column_index: 1,
                bytes: b"replacement".to_vec(),
                extension: "jpeg".into(),
            }],
        )
        .unwrap();
        let replaced_evidence = xlsx_package_evidence(&replaced).unwrap();
        assert_eq!(replaced_evidence.drawings, vec!["xl/drawings/drawing1.xml"]);
        let parts = archive_parts(&replaced).unwrap();
        let drawing = std::str::from_utf8(&parts["xl/drawings/drawing1.xml"]).unwrap();
        assert!(drawing.contains("<xdr:row>4</xdr:row>"));
        assert!(!drawing.contains("<xdr:row>1</xdr:row>"));
    }

    #[test]
    fn package_evidence_types_controls_and_vml() {
        let input = workbook();
        let with_vml =
            rewrite_archive_parts(&input, &[], Some(("xl/drawings/vmlDrawing1.vml", b"vml")))
                .unwrap();
        let with_control =
            rewrite_archive_parts(&with_vml, &[], Some(("xl/ctrlProps/ctrlProp1.xml", b"control")))
                .unwrap();
        let evidence = xlsx_package_evidence(&with_control).unwrap();
        assert_eq!(evidence.vml_drawings, vec!["xl/drawings/vmlDrawing1.vml"]);
        assert_eq!(evidence.control_properties, vec!["xl/ctrlProps/ctrlProp1.xml"]);
    }

    #[test]
    fn package_comparison_proves_non_target_parts_and_reports_drift() {
        let input = workbook();
        let changed =
            rewrite_archive_parts(&input, &[("xl/styles.xml", b"changed")], None).unwrap();
        let allowed = xlsx_compare_packages(&input, &changed, &["xl/styles.xml".into()]).unwrap();
        assert!(allowed.passed);
        let refused = xlsx_compare_packages(&input, &changed, &[]).unwrap();
        assert!(!refused.passed);
        assert_eq!(refused.mismatched_parts, vec!["xl/styles.xml"]);
    }
}

#[cfg(test)]
mod package_cost_tests {
    use super::*;
    use std::time::{Duration, Instant};

    /// Kill the run and fail the test if `work` has not finished inside `KILL`.
    ///
    /// `runs` repeats give the fastest observed time, so a busy build machine
    /// cannot turn a cost regression check into a coin flip.
    fn fastest(label: &'static str, runs: u32, work: impl Fn() + Send + 'static) -> Duration {
        let (sender, receiver) = std::sync::mpsc::channel();
        std::thread::spawn(move || {
            let mut best = Duration::MAX;
            for _ in 0..runs {
                let started = Instant::now();
                work();
                best = best.min(started.elapsed());
            }
            let _ = sender.send(best);
        });
        match receiver.recv_timeout(KILL) {
            Ok(elapsed) => elapsed,
            Err(_) => {
                eprintln!("{label} did not finish within {KILL:?}; killing the run");
                std::process::exit(101);
            }
        }
    }

    const KILL: Duration = Duration::from_secs(20);
    const BUDGET: Duration = Duration::from_secs(3);

    fn sheet_locator() -> SourceLocator {
        SourceLocator {
            format: "xlsx".into(),
            part: "xl/worksheets/sheet1.xml".into(),
            kind: SourceNodeKind::Sheet,
            native_id: Some("rId1".into()),
            native_name: Some("Data".into()),
            path: vec![0],
        }
    }

    /// A valid workbook with `cells` populated cells and `fillers` unrelated parts of
    /// `filler_bytes` each. The fillers stand in for the drawings, media, charts and
    /// macro streams a real workbook carries.
    fn workbook(cells: u32, fillers: u32, filler_bytes: usize) -> Vec<u8> {
        let mut sheet = String::from(
            r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>"#,
        );
        for row in 1..=cells {
            sheet.push_str(&format!(r#"<row r="{row}"><c r="A{row}"><v>{row}</v></c></row>"#));
        }
        sheet.push_str("</sheetData></worksheet>");
        let mut writer = zip::ZipWriter::new(Cursor::new(Vec::new()));
        let options = zip::write::SimpleFileOptions::default();
        {
            let mut add = |name: &str, body: &[u8]| {
                writer.start_file(name, options).unwrap();
                writer.write_all(body).unwrap();
            };
            add("[Content_Types].xml", br#"<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="bin" ContentType="application/octet-stream"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>"#);
            add("_rels/.rels", br#"<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="r" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>"#);
            add("xl/workbook.xml", br#"<?xml version="1.0"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Data" sheetId="1" r:id="rId1"/></sheets></workbook>"#);
            add("xl/_rels/workbook.xml.rels", br#"<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>"#);
            add("xl/styles.xml", br#"<?xml version="1.0"?><styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts count="1"><font><name val="Aptos"/><sz val="11"/></font></fonts><fills count="1"><fill><patternFill patternType="none"/></fill></fills><borders count="1"><border/></borders><cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs></styleSheet>"#);
            add("xl/worksheets/sheet1.xml", sheet.as_bytes());
            // Incompressible bodies, so a reintroduced inflate-and-re-deflate pass costs
            // real time instead of hiding behind a trivially compressible fixture.
            let mut state = 0x2545_f491_4f6c_dd1du64;
            let mut body = vec![0u8; filler_bytes];
            for index in 0..fillers {
                for byte in body.iter_mut() {
                    state ^= state << 13;
                    state ^= state >> 7;
                    state ^= state << 17;
                    *byte = (state >> 24) as u8;
                }
                add(&format!("custom/blob{index}.bin"), &body);
            }
        }
        writer.finish().unwrap().into_inner()
    }

    fn placements(count: u32) -> Vec<XlsxImagePlacement> {
        (0..count)
            .map(|index| XlsxImagePlacement {
                row_index: index,
                column_index: 1,
                bytes: format!("png-payload-{index}").into_bytes(),
                extension: "png".into(),
            })
            .collect()
    }

    /// Styling one cell must cost one archive pass, whatever else the package holds.
    ///
    /// The old shape opened the archive seven times, re-deflated every untouched part
    /// on three of them and ran a full semantic parse, so its cost tracked package
    /// size rather than the one cell being styled.
    #[test]
    fn styling_one_cell_costs_one_archive_pass_not_seven() {
        let bytes = workbook(64, 40, 64 * 1024);
        assert!(
            bytes.len() > 2_000_000,
            "fixture must be large enough to expose re-deflation, got {} bytes",
            bytes.len()
        );
        let baseline_bytes = bytes.clone();
        let baseline = fastest("raw archive pass", 3, move || {
            commit_archive_raw(&baseline_bytes, &BTreeMap::new(), &[]).unwrap();
        });
        let elapsed = fastest("style one cell", 3, move || {
            let (_, ledger) =
                xlsx_style_cell_at(&bytes, &sheet_locator(), "A9", Some("FFFFCC00"), true).unwrap();
            assert_eq!(ledger.entries.iter().filter(|entry| !entry.byte_identical).count(), 2);
        });
        assert!(elapsed < BUDGET, "styling one cell took {elapsed:?}, budget {BUDGET:?}");
        assert!(
            elapsed < baseline * 8,
            "styling one cell took {elapsed:?}; one raw archive pass of the same \
             package is {baseline:?}, so untouched parts are being reprocessed"
        );
    }

    /// Cost grows with the worksheet's real cells, never with grid size or package bulk.
    #[test]
    fn styling_scales_linearly_with_worksheet_cells() {
        let measure = |cells: u32, label: &'static str| {
            let bytes = workbook(cells, 4, 4 * 1024);
            fastest(label, 3, move || {
                xlsx_style_cell_at(&bytes, &sheet_locator(), "A9", Some("FFFFCC00"), true).unwrap();
            })
        };
        let small = measure(2_000, "style in 2k-cell worksheet");
        let large = measure(8_000, "style in 8k-cell worksheet");
        assert!(large < BUDGET, "8k-cell worksheet took {large:?}, budget {BUDGET:?}");
        let ratio = large.as_secs_f64() / small.as_secs_f64().max(1e-6);
        assert!(
            ratio < 8.0,
            "4x the cells cost {ratio:.1}x the time ({small:?} then {large:?}), \
             which is worse than linear in real content"
        );
    }

    /// Adding N images must commit the archive once, not once per image.
    ///
    /// The old shape ran N+7 full zip round trips, so a 32-image run paid roughly
    /// five times a 1-image run. One commit makes the two runs the same price.
    #[test]
    fn many_images_commit_the_archive_once() {
        let bytes = workbook(64, 40, 64 * 1024);
        let measure = |count: u32, label: &'static str| {
            let bytes = bytes.clone();
            fastest(label, 3, move || {
                let (output, _) =
                    xlsx_set_sheet_images(&bytes, &sheet_locator(), &placements(count)).unwrap();
                let parts = archive_parts(&output).unwrap();
                for index in 0..count {
                    assert!(parts.contains_key(&format!("xl/media/image{}.png", index + 1)));
                }
            })
        };
        let one = measure(1, "add 1 image");
        let many = measure(32, "add 32 images");
        assert!(many < BUDGET, "32 images took {many:?}, budget {BUDGET:?}");
        let growth = many.as_secs_f64() / one.as_secs_f64().max(1e-6);
        assert!(
            growth < 3.0,
            "32 images cost {growth:.1}x one image ({one:?} then {many:?}), \
             so the archive is being re-round-tripped per image"
        );
    }
}

pub(crate) fn xml_error(error: quick_xml::Error) -> ConvertError {
    ConvertError::malformed(format!("cannot write XLSX XML: {error}"))
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::model::{SourceMetadata, SpreadsheetSheetVisibility};
    use crate::{Format, to_document_with_source};

    fn fixture() -> Vec<u8> {
        let parts = [
            ("[Content_Types].xml", br#"<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>"#.as_slice()),
            ("_rels/.rels", br#"<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="r" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>"#.as_slice()),
            ("xl/workbook.xml", br#"<?xml version="1.0"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Locked" sheetId="4" state="veryHidden" r:id="rId1"/></sheets></workbook>"#.as_slice()),
            ("xl/styles.xml", br#"<?xml version="1.0"?><styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><numFmts count="1"><numFmt numFmtId="164" formatCode="0.00"/></numFmts><fonts count="1"><font><name val="Aptos"/><sz val="11"/><b/><i/></font></fonts><fills count="1"><fill><patternFill patternType="solid"><fgColor rgb="FFFF0000"/></patternFill></fill></fills><borders count="1"><border><left style="thin"/></border></borders><cellXfs count="9"><xf/><xf/><xf/><xf/><xf/><xf/><xf/><xf/><xf numFmtId="164" fontId="0" fillId="0" borderId="0"><alignment horizontal="center" vertical="top" wrapText="1"/><protection locked="0" hidden="1"/></xf></cellXfs></styleSheet>"#.as_slice()),
            ("xl/_rels/workbook.xml.rels", br#"<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>"#.as_slice()),
            ("xl/worksheets/sheet1.xml", br#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1"><c r="A1" s="7" cm="2" vm="3" ph="1"><f>1+2</f><v>3</v></c><c r="B1" s="8"/></row><row r="2"><c r="A2" s="7"><v>old</v></c><c r="B2" s="8"><f>A2</f><v>old</v></c></row></sheetData><mergeCells><mergeCell ref="A1:B1"/></mergeCells><sheetProtection sheet="1"/><dataValidations><dataValidation sqref="A2:B1048576" type="list"/></dataValidations><tableParts count="1"><tablePart xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rIdTable"/></tableParts></worksheet>"#.as_slice()),
            ("xl/worksheets/_rels/sheet1.xml.rels", br#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdTable" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/table" Target="../tables/table1.xml"/></Relationships>"#.as_slice()),
            ("xl/tables/table1.xml", br#"<table xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" id="1" name="Facts" displayName="Facts" ref="A1:B2"><autoFilter ref="A1:B2"/></table>"#.as_slice()),
            ("xl/drawings/drawing1.xml", b"drawing-exact".as_slice()),
            ("xl/charts/chart1.xml", b"chart-exact".as_slice()),
            ("xl/comments1.xml", b"comments-exact".as_slice()),
            ("xl/vbaProject.bin", b"macro-exact".as_slice()),
            ("custom/unknown.bin", b"unknown-exact".as_slice()),
        ];
        let mut writer = zip::ZipWriter::new(Cursor::new(Vec::new()));
        for (name, bytes) in parts {
            writer.start_file(name, zip::write::SimpleFileOptions::default()).unwrap();
            writer.write_all(bytes).unwrap();
        }
        writer.finish().unwrap().into_inner()
    }

    fn sheet_locator(bytes: &[u8]) -> SourceLocator {
        to_document_with_source(bytes, Format::Excel)
            .unwrap()
            .source
            .nodes
            .into_iter()
            .find(|node| node.locator.kind == SourceNodeKind::Sheet)
            .unwrap()
            .locator
    }

    fn locator(bytes: &[u8], address: &str) -> SourceLocator {
        to_document_with_source(bytes, Format::Excel)
            .unwrap()
            .source
            .nodes
            .into_iter()
            .find(|node| node.locator.native_id.as_deref() == Some(address))
            .unwrap()
            .locator
    }

    #[test]
    fn noop_is_exact_and_capabilities_are_xlsx_only() {
        let bytes = fixture();
        let parsed = to_document_with_source(&bytes, Format::Excel).unwrap();
        let Some(SourceMetadata::Workbook { capabilities, .. }) = &parsed.source.nodes[0].metadata
        else {
            panic!()
        };
        assert_eq!(capabilities, &["cell.setValue", "cell.setFormula", "cell.clear"]);
        assert!(parsed.source.nodes.iter().any(|node| matches!(
            node.metadata,
            Some(SourceMetadata::Sheet { visibility: SpreadsheetSheetVisibility::VeryHidden, .. })
        )));
        let (output, ledger) = xlsx_noop(&bytes).unwrap();
        assert_eq!(output, bytes);
        assert!(ledger.is_byte_identical());
    }

    #[test]
    fn edits_preserve_style_structures_and_every_unrelated_part() {
        let bytes = fixture();
        for edit in [
            XlsxCellEdit::SetValue(XlsxValue::String("approved".into())),
            XlsxCellEdit::SetValue(XlsxValue::Number(4.5)),
            XlsxCellEdit::SetValue(XlsxValue::Boolean(true)),
            XlsxCellEdit::SetFormula("SUM(4,5)".into()),
            XlsxCellEdit::Clear,
        ] {
            let (output, ledger) =
                xlsx_edit_cell(&bytes, &locator(&bytes, "A1"), edit.clone()).unwrap();
            assert_eq!(ledger.entries.iter().filter(|entry| !entry.byte_identical).count(), 1);
            assert_eq!(
                ledger.entries.iter().find(|entry| !entry.byte_identical).unwrap().part,
                "xl/worksheets/sheet1.xml"
            );
            let parts = archive_parts(&output).unwrap();
            let sheet = std::str::from_utf8(&parts["xl/worksheets/sheet1.xml"]).unwrap();
            assert!(
                sheet.contains("r=\"A1\" s=\"7\" cm=\"2\" vm=\"3\" ph=\"1\""),
                "native cell attributes survive: {sheet}"
            );
            assert!(sheet.contains("mergeCell ref=\"A1:B1\""));
            assert!(sheet.contains("dataValidation sqref=\"A2:B1048576\""));
            for part in [
                "xl/drawings/drawing1.xml",
                "xl/charts/chart1.xml",
                "xl/comments1.xml",
                "xl/vbaProject.bin",
                "custom/unknown.bin",
            ] {
                assert_eq!(parts[part], archive_parts(&bytes).unwrap()[part]);
            }
            to_document_with_source(&output, Format::Excel).unwrap();
            if matches!(edit, XlsxCellEdit::SetFormula(_)) {
                let sheet = std::str::from_utf8(&parts["xl/worksheets/sheet1.xml"]).unwrap();
                assert!(sheet.contains("<f>SUM(4,5)</f>"));
                assert!(!sheet.contains("<v>3</v>"), "writer removes stale cache");
            }
        }
    }

    #[test]
    fn styled_blank_is_addressable_and_non_xlsx_locators_are_refused() {
        let bytes = fixture();
        let blank = locator(&bytes, "B1");
        let (output, _) = xlsx_edit_cell(
            &bytes,
            &blank,
            XlsxCellEdit::SetValue(XlsxValue::String("filled".into())),
        )
        .unwrap();
        assert!(
            std::str::from_utf8(&archive_parts(&output).unwrap()["xl/worksheets/sheet1.xml"])
                .unwrap()
                .contains("r=\"B1\" s=\"8\"")
        );
        let mut wrong = blank;
        wrong.format = "ods".into();
        assert!(matches!(
            xlsx_edit_cell(&bytes, &wrong, XlsxCellEdit::Clear),
            Err(ConvertError::Unsupported(_))
        ));
    }

    #[test]
    fn sheet_addressed_write_creates_cells_and_rows_in_native_order() {
        let bytes = fixture();
        let parsed = to_document_with_source(&bytes, Format::Excel).unwrap();
        let sheet = parsed
            .source
            .nodes
            .iter()
            .find(|node| node.locator.kind == SourceNodeKind::Sheet)
            .unwrap()
            .locator
            .clone();
        assert_eq!(sheet.part, "xl/worksheets/sheet1.xml");
        let (with_cell, _) = xlsx_edit_cell_at(
            &bytes,
            &sheet,
            "C1",
            XlsxCellEdit::SetValue(XlsxValue::String("new column".into())),
        )
        .unwrap();
        let (with_row, ledger) = xlsx_edit_cell_at(
            &with_cell,
            &sheet,
            "A3",
            XlsxCellEdit::SetValue(XlsxValue::Number(7.0)),
        )
        .unwrap();
        assert_eq!(ledger.entries.iter().filter(|entry| !entry.byte_identical).count(), 1);
        let xml = archive_parts(&with_row).unwrap();
        let sheet_xml = std::str::from_utf8(&xml["xl/worksheets/sheet1.xml"]).unwrap();
        assert!(sheet_xml.contains("<c r=\"C1\" t=\"inlineStr\">"));
        assert!(sheet_xml.contains("<row r=\"3\"><c r=\"A3\"><v>7</v></c></row>"));
        let reopened = to_document_with_source(&with_row, Format::Excel).unwrap();
        assert!(reopened.source.nodes.iter().any(|node| {
            matches!(&node.metadata, Some(SourceMetadata::Cell(cell)) if cell.address == "C1" && cell.raw_value == "new column")
        }));
        assert!(reopened.source.nodes.iter().any(|node| {
            matches!(&node.metadata, Some(SourceMetadata::Cell(cell)) if cell.address == "A3" && cell.raw_value == "7")
        }));
    }

    #[test]
    fn batch_edit_writes_many_cells_and_widths_in_one_valid_package() {
        let bytes = fixture();
        let parsed = to_document_with_source(&bytes, Format::Excel).unwrap();
        let sheet = parsed
            .source
            .nodes
            .iter()
            .find(|node| node.locator.kind == SourceNodeKind::Sheet)
            .unwrap()
            .locator
            .clone();
        let edits = (1..=500)
            .map(|row| XlsxBatchCellEdit {
                sheet: sheet.clone(),
                address: format!("C{row}"),
                edit: XlsxCellEdit::SetValue(XlsxValue::String(format!("value {row}"))),
                fill_color: None,
                wrap_text: true,
            })
            .collect::<Vec<_>>();
        let widths = vec![XlsxBatchColumnWidth { sheet, column: 3, width: 42.0 }];
        let (output, ledger) = xlsx_batch_edit(&bytes, &edits, &widths).unwrap();
        assert_eq!(ledger.entries.iter().filter(|entry| !entry.byte_identical).count(), 2);
        let reopened = to_document_with_source(&output, Format::Excel).unwrap();
        assert!(reopened.source.nodes.iter().any(|node| {
            node.locator.native_id.as_deref() == Some("C500")
                && node.text.as_deref() == Some("value 500")
        }));
    }

    #[test]
    fn batch_edit_creates_first_cell_in_new_blank_sheet() {
        let bytes = fixture();
        let parsed = to_document_with_source(&bytes, Format::Excel).unwrap();
        let workbook = parsed
            .source
            .nodes
            .iter()
            .find(|node| node.locator.kind == SourceNodeKind::Workbook)
            .unwrap();
        let (bytes, _) = xlsx_add_sheet(&bytes, &workbook.locator, "Blank").unwrap();
        let parsed = to_document_with_source(&bytes, Format::Excel).unwrap();
        let sheet = parsed
            .source
            .nodes
            .iter()
            .find(|node| node.locator.native_name.as_deref() == Some("Blank"))
            .unwrap()
            .locator
            .clone();
        let edits = vec![XlsxBatchCellEdit {
            sheet,
            address: "A1".into(),
            edit: XlsxCellEdit::SetValue(XlsxValue::String("header".into())),
            fill_color: None,
            wrap_text: true,
        }];
        let (output, _) = xlsx_batch_edit(&bytes, &edits, &[]).unwrap();
        let reopened = to_document_with_source(&output, Format::Excel).unwrap();
        assert!(reopened.source.nodes.iter().any(|node| node.text.as_deref() == Some("header")));
    }

    /// The real MQM report shape: 5 worksheets, 217 rows, 9 columns, styled header and
    /// wrapped body cells, written in one batch call.
    fn mqm_workload() -> (Vec<u8>, Vec<XlsxBatchCellEdit>, Vec<XlsxBatchColumnWidth>) {
        const SHEETS: usize = 5;
        const ROWS: u32 = 217;
        const COLUMNS: u32 = 9;
        let template = xlsx_build(&XlsxBuildWorkbook {
            sheets: (0..SHEETS)
                .map(|index| XlsxBuildSheet {
                    name: format!("Sheet{}", index + 1),
                    rows: vec![
                        (0..COLUMNS)
                            .map(|column| XlsxBuildCell {
                                value: Some(XlsxValue::String(format!("Header {column}"))),
                                style: Some(0),
                                ..XlsxBuildCell::default()
                            })
                            .collect(),
                    ],
                    column_widths: vec![14.0; COLUMNS as usize],
                    frozen_rows: 1,
                    auto_filter: Some("A1:I218".into()),
                    ..XlsxBuildSheet::default()
                })
                .collect(),
            styles: vec![XlsxBuildStyle {
                bold: true,
                wrap_text: true,
                ..XlsxBuildStyle::default()
            }],
        })
        .unwrap();
        let parsed = to_document_with_source(&template, Format::Excel).unwrap();
        let sheets = parsed
            .source
            .nodes
            .iter()
            .filter(|node| node.locator.kind == SourceNodeKind::Sheet)
            .map(|node| node.locator.clone())
            .collect::<Vec<_>>();
        assert_eq!(sheets.len(), SHEETS);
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
                    let address = format!("{}{row}", column_name(column as usize - 1));
                    cell_edits.push(XlsxBatchCellEdit {
                        sheet: sheet.clone(),
                        address,
                        edit: XlsxCellEdit::SetValue(XlsxValue::String(format!(
                            "MQM finding {row}/{column} with enough prose to look like real segment text"
                        ))),
                        fill_color: if column == 1 { Some("FFEEEEEE".into()) } else { None },
                        wrap_text: column > 1,
                    });
                }
            }
        }
        assert_eq!(cell_edits.len(), SHEETS * ROWS as usize * COLUMNS as usize);
        (template, cell_edits, column_widths)
    }

    #[test]
    fn batch_edit_writes_the_real_mqm_workload_well_under_one_second() {
        let (template, cell_edits, column_widths) = mqm_workload();
        let started = std::time::Instant::now();
        let (output, ledger) = xlsx_batch_edit(&template, &cell_edits, &column_widths).unwrap();
        let elapsed = started.elapsed();
        println!(
            "MQM batch: {} cells, {} widths in {:?}",
            cell_edits.len(),
            column_widths.len(),
            elapsed
        );
        assert_eq!(ledger.entries.iter().filter(|entry| !entry.byte_identical).count(), 6);
        let reopened = to_document_with_source(&output, Format::Excel).unwrap();
        assert!(reopened.source.nodes.iter().any(|node| {
            node.locator.native_id.as_deref() == Some("I218")
                && node.text.as_deref().is_some_and(|text| text.starts_with("MQM finding 218/9"))
        }));
        assert!(
            elapsed < std::time::Duration::from_secs(1),
            "MQM batch edit took {elapsed:?}, which is not well under one second"
        );
    }

    /// Editing one address twice in a batch must leave one cell, not two, and keep the last
    /// value, exactly as separate one-cell calls would.
    #[test]
    fn batch_edit_keeps_one_cell_and_the_last_value_for_a_repeated_address() {
        let bytes = fixture();
        let sheet = sheet_locator(&bytes);
        let write = |text: &str| XlsxBatchCellEdit {
            sheet: sheet.clone(),
            address: "A2".into(),
            edit: XlsxCellEdit::SetValue(XlsxValue::String(text.into())),
            fill_color: None,
            wrap_text: false,
        };
        let (output, _) = xlsx_batch_edit(&bytes, &[write("first"), write("second")], &[]).unwrap();
        let xml =
            String::from_utf8(archive_parts(&output).unwrap()["xl/worksheets/sheet1.xml"].clone())
                .unwrap();
        assert_eq!(xml.matches(r#"r="A2""#).count(), 1);
        assert!(xml.contains("second"));
        assert!(!xml.contains("first"));
    }

    /// A self-closing row carries height and style. Growing it must keep that row element
    /// rather than emitting a second row with the same number.
    #[test]
    fn batch_edit_grows_a_self_closing_row_in_place() {
        let bytes = fixture();
        let sheet = sheet_locator(&bytes);
        let with_empty_row = {
            let xml = String::from_utf8(
                archive_parts(&bytes).unwrap()["xl/worksheets/sheet1.xml"].clone(),
            )
            .unwrap()
            .replace(
                "</sheetData>",
                r#"<row r="3" ht="30" customHeight="1"/><row r="9"><c r="A9"><v>9</v></c></row></sheetData>"#,
            );
            rewrite_archive_parts(&bytes, &[("xl/worksheets/sheet1.xml", xml.as_bytes())], None)
                .unwrap()
        };
        let edits = vec![XlsxBatchCellEdit {
            sheet,
            address: "B3".into(),
            edit: XlsxCellEdit::SetValue(XlsxValue::String("into empty row".into())),
            fill_color: None,
            wrap_text: false,
        }];
        let (output, _) = xlsx_batch_edit(&with_empty_row, &edits, &[]).unwrap();
        let xml =
            String::from_utf8(archive_parts(&output).unwrap()["xl/worksheets/sheet1.xml"].clone())
                .unwrap();
        assert_eq!(xml.matches(r#"<row r="3""#).count(), 1);
        assert!(xml.contains(r#"<row r="3" ht="30" customHeight="1"><c r="B3""#));
        let reopened = to_document_with_source(&output, Format::Excel).unwrap();
        assert!(
            reopened.source.nodes.iter().any(|node| node.text.as_deref() == Some("into empty row"))
        );
    }

    /// A cell the batch creates inherits its column style, and a requested width keeps that
    /// style on the column, so batch and one-cell writing agree.
    #[test]
    fn batch_created_cells_inherit_column_style_and_widths_keep_it() {
        let bytes = fixture();
        let sheet = sheet_locator(&bytes);
        let with_column_style = {
            let xml = String::from_utf8(
                archive_parts(&bytes).unwrap()["xl/worksheets/sheet1.xml"].clone(),
            )
            .unwrap()
            .replace(
                "<sheetData>",
                r#"<cols><col min="4" max="4" width="20" style="8"/></cols><sheetData>"#,
            );
            rewrite_archive_parts(&bytes, &[("xl/worksheets/sheet1.xml", xml.as_bytes())], None)
                .unwrap()
        };
        let edit = XlsxBatchCellEdit {
            sheet: sheet.clone(),
            address: "D2".into(),
            edit: XlsxCellEdit::SetValue(XlsxValue::String("styled column".into())),
            fill_color: None,
            wrap_text: false,
        };
        let widths = vec![XlsxBatchColumnWidth { sheet: sheet.clone(), column: 4, width: 42.0 }];
        let (batched, _) =
            xlsx_batch_edit(&with_column_style, std::slice::from_ref(&edit), &widths).unwrap();
        let batched_xml =
            String::from_utf8(archive_parts(&batched).unwrap()["xl/worksheets/sheet1.xml"].clone())
                .unwrap();
        assert!(batched_xml.contains(r#"<c r="D2" s="8" t="inlineStr">"#));
        // Setting the width keeps the column style the new cell inherited from.
        assert!(batched_xml.contains(r#"style="8""#));
        assert!(batched_xml.contains(r#"width="42""#));

        let (single, _) =
            xlsx_edit_cell_at(&with_column_style, &sheet, "D2", edit.edit.clone()).unwrap();
        let single_xml =
            String::from_utf8(archive_parts(&single).unwrap()["xl/worksheets/sheet1.xml"].clone())
                .unwrap();
        assert!(single_xml.contains(r#"<c r="D2" s="8" t="inlineStr">"#));
    }

    /// Widths land whether the worksheet already declares the column, declares a different
    /// one, or has no cols block at all.
    #[test]
    fn batch_widths_reach_declared_and_undeclared_columns() {
        let bytes = fixture();
        let sheet = sheet_locator(&bytes);
        let widths = [1u32, 2, 7]
            .into_iter()
            .map(|column| XlsxBatchColumnWidth {
                sheet: sheet.clone(),
                column,
                width: 10.0 + f64::from(column),
            })
            .collect::<Vec<_>>();
        let (output, ledger) = xlsx_batch_edit(&bytes, &[], &widths).unwrap();
        assert_eq!(ledger.entries.iter().filter(|entry| !entry.byte_identical).count(), 1);
        let xml =
            String::from_utf8(archive_parts(&output).unwrap()["xl/worksheets/sheet1.xml"].clone())
                .unwrap();
        assert_eq!(xml.matches("<cols>").count(), 1);
        for (column, width) in [(1, "11"), (2, "12"), (7, "17")] {
            assert!(
                xml.contains(&format!(
                    r#"<col min="{column}" max="{column}" width="{width}" customWidth="1"/>"#
                )),
                "column {column} width missing from {xml}"
            );
        }
    }

    #[test]
    fn table_resize_changes_only_the_table_part_and_reopens() {
        let bytes = fixture();
        let parsed = to_document_with_source(&bytes, Format::Excel).unwrap();
        let table = parsed
            .source
            .nodes
            .iter()
            .find(|node| node.locator.kind == SourceNodeKind::Table)
            .unwrap();
        let (output, ledger) = xlsx_resize_table(&bytes, &table.locator, "A1:C20").unwrap();
        assert_eq!(ledger.entries.iter().filter(|entry| !entry.byte_identical).count(), 1);
        assert_eq!(
            ledger.entries.iter().find(|entry| !entry.byte_identical).unwrap().part,
            "xl/tables/table1.xml"
        );
        let reopened = to_document_with_source(&output, Format::Excel).unwrap();
        assert!(reopened.source.nodes.iter().any(|node| matches!(
            &node.metadata,
            Some(SourceMetadata::SpreadsheetTable { reference, .. }) if reference == "A1:C20"
        )));
    }

    #[test]
    fn table_growth_clones_template_styles_formulas_and_keeps_validation() {
        let bytes = fixture();
        let parsed = to_document_with_source(&bytes, Format::Excel).unwrap();
        let sheet = parsed
            .source
            .nodes
            .iter()
            .find(|node| node.locator.kind == SourceNodeKind::Sheet)
            .unwrap();
        let table = parsed
            .source
            .nodes
            .iter()
            .find(|node| node.locator.kind == SourceNodeKind::Table)
            .unwrap();
        let (output, ledger) =
            xlsx_ensure_table_rows(&bytes, &sheet.locator, &table.locator, 2, 4).unwrap();
        assert_eq!(ledger.entries.iter().filter(|entry| !entry.byte_identical).count(), 2);
        let parts = archive_parts(&output).unwrap();
        let worksheet = std::str::from_utf8(&parts["xl/worksheets/sheet1.xml"]).unwrap();
        assert!(worksheet.contains("<row r=\"5\">"));
        assert!(worksheet.contains("r=\"A5\"></c>"), "{worksheet}");
        assert!(worksheet.contains("r=\"B5\"><f>A2</f>"), "{worksheet}");
        assert!(worksheet.contains("dataValidation sqref=\"A2:B1048576\""));
        let table_xml = std::str::from_utf8(&parts["xl/tables/table1.xml"]).unwrap();
        assert!(table_xml.contains("ref=\"A1:B5\""));
        let reopened = to_document_with_source(&output, Format::Excel).unwrap();
        assert!(
            reopened
                .source
                .nodes
                .iter()
                .any(|node| node.locator.native_id.as_deref() == Some("B5"))
        );
    }

    #[test]
    fn existing_sheet_rename_changes_only_workbook_identity() {
        let bytes = fixture();
        let parsed = to_document_with_source(&bytes, Format::Excel).unwrap();
        let sheet = parsed
            .source
            .nodes
            .iter()
            .find(|node| node.locator.kind == SourceNodeKind::Sheet)
            .unwrap();
        let (output, ledger) = xlsx_rename_sheet(&bytes, &sheet.locator, "Results").unwrap();
        assert_eq!(ledger.entries.iter().filter(|entry| !entry.byte_identical).count(), 1);
        assert_eq!(
            ledger.entries.iter().find(|entry| !entry.byte_identical).unwrap().part,
            "xl/workbook.xml"
        );
        let reopened = to_document_with_source(&output, Format::Excel).unwrap();
        assert!(reopened.source.nodes.iter().any(|node| matches!(&node.metadata, Some(SourceMetadata::Sheet { name, .. }) if name == "Results")));
    }

    #[test]
    fn protected_sheet_with_list_validations_reports_counts() {
        let bytes = fixture();
        let parsed = to_document_with_source(&bytes, Format::Excel).unwrap();
        let sheet = parsed
            .source
            .nodes
            .iter()
            .find(|node| node.locator.kind == SourceNodeKind::Sheet)
            .unwrap();
        assert!(matches!(
            &sheet.metadata,
            Some(SourceMetadata::Sheet { protected: true, data_validation_count: 1, .. })
        ));
    }

    #[test]
    fn existing_sheet_visibility_hides_and_very_hides_named_sheet() {
        let bytes = xlsx_build(&XlsxBuildWorkbook {
            sheets: vec![
                XlsxBuildSheet { name: "Visible".into(), ..Default::default() },
                XlsxBuildSheet { name: "Other".into(), ..Default::default() },
            ],
            ..Default::default()
        })
        .unwrap();
        let parsed = to_document_with_source(&bytes, Format::Excel).unwrap();
        let sheet = parsed
            .source
            .nodes
            .iter()
            .find(|node| matches!(&node.metadata, Some(SourceMetadata::Sheet { name, .. }) if name == "Visible"))
            .unwrap();
        let original = archive_parts(&bytes).unwrap();
        let (hidden, ledger) =
            xlsx_set_sheet_visibility(&bytes, &sheet.locator, SpreadsheetSheetVisibility::Hidden)
                .unwrap();
        assert_eq!(ledger.entries.iter().filter(|entry| !entry.byte_identical).count(), 1);
        assert_eq!(
            ledger.entries.iter().find(|entry| !entry.byte_identical).unwrap().part,
            "xl/workbook.xml"
        );
        assert_eq!(
            original.get("xl/worksheets/sheet1.xml"),
            archive_parts(&hidden).unwrap().get("xl/worksheets/sheet1.xml")
        );
        let hidden_doc = to_document_with_source(&hidden, Format::Excel).unwrap();
        assert!(hidden_doc.source.nodes.iter().any(|node| matches!(
            &node.metadata,
            Some(SourceMetadata::Sheet {
                name,
                visibility: SpreadsheetSheetVisibility::Hidden,
                ..
            }) if name == "Visible"
        )));
        let (very_hidden, _) = xlsx_set_sheet_visibility(
            &hidden,
            &sheet.locator,
            SpreadsheetSheetVisibility::VeryHidden,
        )
        .unwrap();
        let very_hidden_doc = to_document_with_source(&very_hidden, Format::Excel).unwrap();
        assert!(very_hidden_doc.source.nodes.iter().any(|node| matches!(
            &node.metadata,
            Some(SourceMetadata::Sheet {
                name,
                visibility: SpreadsheetSheetVisibility::VeryHidden,
                ..
            }) if name == "Visible"
        )));
        let very_hidden_parts = archive_parts(&very_hidden).unwrap();
        let workbook = std::str::from_utf8(&very_hidden_parts["xl/workbook.xml"]).unwrap();
        assert!(workbook.contains("name=\"Visible\""));
        assert!(workbook.contains("state=\"veryHidden\""));
        let (shown, _) = xlsx_set_sheet_visibility(
            &very_hidden,
            &sheet.locator,
            SpreadsheetSheetVisibility::Visible,
        )
        .unwrap();
        let shown_parts = archive_parts(&shown).unwrap();
        let shown_workbook = std::str::from_utf8(&shown_parts["xl/workbook.xml"]).unwrap();
        assert!(!shown_workbook.contains("state="));
    }

    #[test]
    fn sheet_visibility_refuses_malformed_bytes_and_missing_sheet() {
        let sheet = SourceLocator {
            format: "xlsx".into(),
            part: "xl/worksheets/sheet1.xml".into(),
            kind: SourceNodeKind::Sheet,
            native_id: Some("Missing".into()),
            native_name: Some("Missing".into()),
            path: vec![0],
        };
        assert!(
            xlsx_set_sheet_visibility(b"not-zip", &sheet, SpreadsheetSheetVisibility::Hidden)
                .is_err()
        );
        let bytes = xlsx_build(&XlsxBuildWorkbook {
            sheets: vec![XlsxBuildSheet { name: "Present".into(), ..Default::default() }],
            ..Default::default()
        })
        .unwrap();
        assert!(
            xlsx_set_sheet_visibility(&bytes, &sheet, SpreadsheetSheetVisibility::Hidden).is_err()
        );
        let mut not_sheet = sheet.clone();
        not_sheet.kind = SourceNodeKind::Workbook;
        not_sheet.native_name = Some("Present".into());
        assert!(
            xlsx_set_sheet_visibility(&bytes, &not_sheet, SpreadsheetSheetVisibility::Hidden)
                .is_err()
        );
    }

    #[test]
    fn report_builder_emits_protected_very_hidden_list_validation() {
        let bytes = xlsx_build(&XlsxBuildWorkbook {
            sheets: vec![XlsxBuildSheet {
                name: "Locked".into(),
                visibility: SpreadsheetSheetVisibility::VeryHidden,
                protected: true,
                validations: vec![XlsxBuildValidation {
                    sqref: "A1".into(),
                    formula: "\"yes,no\"".into(),
                }],
                rows: vec![vec![XlsxBuildCell {
                    value: Some(XlsxValue::String("yes".into())),
                    ..Default::default()
                }]],
                ..Default::default()
            }],
            ..Default::default()
        })
        .unwrap();
        let parsed = to_document_with_source(&bytes, Format::Excel).unwrap();
        assert!(parsed.source.nodes.iter().any(|node| matches!(
            &node.metadata,
            Some(SourceMetadata::Sheet {
                name,
                visibility: SpreadsheetSheetVisibility::VeryHidden,
                protected: true,
                data_validation_count: 1,
                ..
            }) if name == "Locked"
        )));
    }

    #[test]
    fn existing_workbook_adds_an_addressable_sheet_and_preserves_existing_parts() {
        let bytes = fixture();
        let parsed = to_document_with_source(&bytes, Format::Excel).unwrap();
        let workbook = parsed
            .source
            .nodes
            .iter()
            .find(|node| node.locator.kind == SourceNodeKind::Workbook)
            .unwrap();
        let (output, ledger) = xlsx_add_sheet(&bytes, &workbook.locator, "Added Results").unwrap();
        assert!(ledger.entries.iter().any(|entry| entry.part.starts_with("xl/worksheets/sheet") && !entry.byte_identical));
        let reopened = to_document_with_source(&output, Format::Excel).unwrap();
        let added = reopened.source.nodes.iter().find(|node| matches!(&node.metadata, Some(SourceMetadata::Sheet { name, .. }) if name == "Added Results")).unwrap();
        assert!(added.locator.part.starts_with("xl/worksheets/"));
    }

    #[test]
    fn existing_cell_style_write_retains_value_and_adds_fill_and_wrap() {
        let bytes = fixture();
        let parsed = to_document_with_source(&bytes, Format::Excel).unwrap();
        let sheet = parsed
            .source
            .nodes
            .iter()
            .find(|node| node.locator.kind == SourceNodeKind::Sheet)
            .unwrap();
        let (output, _) =
            xlsx_style_cell_at(&bytes, &sheet.locator, "A2", Some("FFFFCC00"), true).unwrap();
        let reopened = to_document_with_source(&output, Format::Excel).unwrap();
        let cell = reopened
            .source
            .nodes
            .iter()
            .find(|node| {
                node.locator.part == sheet.locator.part
                    && node.locator.native_id.as_deref() == Some("A2")
            })
            .unwrap();
        let Some(SourceMetadata::Cell(cell)) = &cell.metadata else { panic!() };
        assert_eq!(cell.raw_value, "old");
        assert!(cell.style.as_ref().unwrap().fill.contains("FFFFCC00"));
        assert!(cell.style.as_ref().unwrap().wrap_text);
    }

    #[test]
    fn string_edges_keep_excel_whitespace_semantics_and_style_is_reader_evidence() {
        let bytes = fixture();
        let parsed = to_document_with_source(&bytes, Format::Excel).unwrap();
        let a1 = parsed
            .source
            .nodes
            .iter()
            .find(|node| node.locator.native_id.as_deref() == Some("A1"))
            .unwrap();
        let Some(SourceMetadata::Cell(cell)) = &a1.metadata else { panic!() };
        assert_eq!(cell.style_index, Some(7));
        let style = cell.style.as_ref().unwrap();
        assert_eq!(style.number_format, "builtin:0");

        let (output, _) = xlsx_edit_cell(
            &bytes,
            &a1.locator,
            XlsxCellEdit::SetValue(XlsxValue::String("  retained  ".into())),
        )
        .unwrap();
        let parts = archive_parts(&output).unwrap();
        let sheet = std::str::from_utf8(&parts["xl/worksheets/sheet1.xml"]).unwrap();
        assert!(sheet.contains("<t xml:space=\"preserve\">  retained  </t>"));
        let reopened = to_document_with_source(&output, Format::Excel).unwrap();
        assert!(reopened.source.nodes.iter().any(|node| {
            matches!(
                &node.metadata,
                Some(SourceMetadata::Cell(cell))
                    if cell.address == "A1" && cell.raw_value == "  retained  "
            )
        }));
    }

    #[test]
    fn resolved_xlsx_style_is_retained_for_addressed_cell() {
        let bytes = fixture();
        let parsed = to_document_with_source(&bytes, Format::Excel).unwrap();
        let b1 = parsed
            .source
            .nodes
            .iter()
            .find(|node| node.locator.native_id.as_deref() == Some("B1"))
            .unwrap();
        let Some(SourceMetadata::Cell(cell)) = &b1.metadata else { panic!() };
        let style = cell.style.as_ref().unwrap();
        assert_eq!(style.number_format, "0.00");
        assert_eq!(style.font_name, "Aptos");
        assert_eq!(style.font_size, Some(11.0));
        assert!(style.bold && style.italic && style.wrap_text);
        assert_eq!(style.horizontal_alignment, "center");
        assert_eq!(style.vertical_alignment, "top");
        assert_eq!(style.locked, Some(false));
        assert_eq!(style.hidden, Some(true));
        assert!(style.fill.contains("fgColor(rgb=FFFF0000)"));
        assert!(style.border.contains("left(style=thin)"));
    }

    #[test]
    fn report_builder_creates_styled_filtered_protected_multisheet_workbook() {
        let header = XlsxBuildStyle {
            bold: true,
            font_color: Some("FFFFFFFF".into()),
            fill_color: Some("FF23346E".into()),
            wrap_text: true,
            vertical_alignment: Some("center".into()),
            ..Default::default()
        };
        let cell = |value, style| XlsxBuildCell { value: Some(value), formula: None, style };
        let bytes = xlsx_build(&XlsxBuildWorkbook {
            styles: vec![header],
            sheets: vec![
                XlsxBuildSheet {
                    name: "Report".into(),
                    rows: vec![
                        vec![
                            cell(XlsxValue::String("Name".into()), Some(0)),
                            cell(XlsxValue::String("Value".into()), Some(0)),
                        ],
                        vec![
                            cell(XlsxValue::String("Glinda 世界".into()), None),
                            XlsxBuildCell {
                                formula: Some("SUM(1,2)".into()),
                                ..Default::default()
                            },
                        ],
                    ],
                    column_widths: vec![28.0, 14.0],
                    row_heights: vec![22.0],
                    auto_filter: Some("A1:B2".into()),
                    protected: true,
                    frozen_rows: 1,
                    ..Default::default()
                },
                XlsxBuildSheet {
                    name: "Evidence".into(),
                    visibility: SpreadsheetSheetVisibility::VeryHidden,
                    rows: vec![vec![cell(XlsxValue::Boolean(true), None)]],
                    ..Default::default()
                },
            ],
        })
        .unwrap();
        let parsed = to_document_with_source(&bytes, Format::Excel).unwrap();
        assert!(parsed.source.nodes.iter().any(|node| matches!(
            &node.metadata,
            Some(SourceMetadata::Sheet { name, visibility: SpreadsheetSheetVisibility::VeryHidden, .. }) if name == "Evidence"
        )));
        assert!(parsed.source.nodes.iter().any(|node| matches!(
            &node.metadata,
            Some(SourceMetadata::Cell(cell)) if cell.address == "A2" && cell.raw_value == "Glinda 世界"
        )));
        assert!(parsed.source.nodes.iter().any(|node| matches!(
            &node.metadata,
            Some(SourceMetadata::Cell(cell)) if cell.address == "B2" && cell.formula.as_deref() == Some("SUM(1,2)")
        )));
        let parts = archive_parts(&bytes).unwrap();
        let sheet = std::str::from_utf8(&parts["xl/worksheets/sheet1.xml"]).unwrap();
        assert!(sheet.contains("<autoFilter ref=\"A1:B2\"/>"));
        assert!(sheet.contains("<sheetProtection"));
        assert!(sheet.contains("ySplit=\"1\""));
        assert!(sheet.contains("width=\"28\""));
        assert!(std::str::from_utf8(&parts["xl/styles.xml"]).unwrap().contains("FF23346E"));
    }

    #[test]
    fn report_builder_rejects_invalid_names_and_ambiguous_cells() {
        let invalid = XlsxBuildWorkbook {
            sheets: vec![XlsxBuildSheet { name: "bad/name".into(), ..Default::default() }],
            ..Default::default()
        };
        assert!(xlsx_build(&invalid).is_err());
        let ambiguous = XlsxBuildWorkbook {
            sheets: vec![XlsxBuildSheet {
                name: "Report".into(),
                rows: vec![vec![XlsxBuildCell {
                    value: Some(XlsxValue::String("literal".into())),
                    formula: Some("1+1".into()),
                    style: None,
                }]],
                ..Default::default()
            }],
            ..Default::default()
        };
        assert!(xlsx_build(&ambiguous).is_err());
    }

    #[test]
    fn nested_pptx_workbook_edit_changes_only_the_embedding() {
        let workbook = xlsx_build(&XlsxBuildWorkbook {
            sheets: vec![XlsxBuildSheet {
                name: "Chart Data".into(),
                rows: vec![vec![XlsxBuildCell {
                    value: Some(XlsxValue::String("old".into())),
                    ..Default::default()
                }]],
                ..Default::default()
            }],
            ..Default::default()
        })
        .unwrap();
        let base = include_bytes!("../tests/fixtures/pptx/handmade-order.pptx");
        let mut input = zip::ZipArchive::new(Cursor::new(base.as_slice())).unwrap();
        let mut output = zip::ZipWriter::new(Cursor::new(Vec::new()));
        for index in 0..input.len() {
            let mut file = input.by_index(index).unwrap();
            output.start_file(file.name(), zip::write::SimpleFileOptions::default()).unwrap();
            std::io::copy(&mut file, &mut output).unwrap();
        }
        output
            .start_file(
                "ppt/embeddings/Microsoft_Excel_Worksheet1.xlsx",
                zip::write::SimpleFileOptions::default(),
            )
            .unwrap();
        output.write_all(&workbook).unwrap();
        let pptx = output.finish().unwrap().into_inner();
        let parsed = crate::to_document_with_source(&pptx, crate::Format::Pptx).unwrap();
        let embedding = parsed
            .source
            .nodes
            .iter()
            .find(|node| {
                node.locator.kind == SourceNodeKind::PackagePart
                    && node.locator.part.starts_with("ppt/embeddings/")
                    && node.locator.part.ends_with("Microsoft_Excel_Worksheet1.xlsx")
            })
            .unwrap();
        let (changed, ledger) = pptx_edit_embedded_xlsx_cell_at(
            &pptx,
            &embedding.locator,
            "Chart Data",
            "A1",
            XlsxCellEdit::SetValue(XlsxValue::String("new".into())),
        )
        .unwrap();
        assert_eq!(ledger.entries.iter().filter(|entry| !entry.byte_identical).count(), 1);
        assert_eq!(
            ledger.entries.iter().find(|entry| !entry.byte_identical).unwrap().part,
            "ppt/embeddings/Microsoft_Excel_Worksheet1.xlsx"
        );
        let parts = archive_parts(&changed).unwrap();
        let embedded = crate::to_document_with_source(
            &parts["ppt/embeddings/Microsoft_Excel_Worksheet1.xlsx"],
            crate::Format::Excel,
        )
        .unwrap();
        assert!(embedded.source.nodes.iter().any(|node| matches!(
            &node.metadata,
            Some(SourceMetadata::Cell(cell)) if cell.address == "A1" && cell.raw_value == "new"
        )));
    }

    #[test]
    fn sheet_visibility_rewrite_is_workbook_only() {
        let bytes = xlsx_build(&XlsxBuildWorkbook {
            sheets: vec![
                XlsxBuildSheet {
                    name: "Data".into(),
                    rows: vec![vec![XlsxBuildCell {
                        value: Some(XlsxValue::String("keep".into())),
                        ..Default::default()
                    }]],
                    ..Default::default()
                },
                XlsxBuildSheet { name: "Notes".into(), ..Default::default() },
            ],
            ..Default::default()
        })
        .unwrap();
        let before = archive_parts(&bytes).unwrap();
        let notes = crate::formats::parse_with_source(&bytes, crate::Format::Excel)
            .unwrap()
            .source
            .nodes
            .into_iter()
            .find(|node| {
                node.locator.kind == SourceNodeKind::Sheet
                    && node.locator.native_name.as_deref() == Some("Notes")
            })
            .unwrap()
            .locator;
        let (output, _) =
            xlsx_set_sheet_visibility(&bytes, &notes, SpreadsheetSheetVisibility::VeryHidden)
                .unwrap();
        let parsed = crate::formats::parse_with_source(&output, crate::Format::Excel).unwrap();
        assert!(parsed.source.nodes.iter().any(|node| matches!(
            &node.metadata,
            Some(SourceMetadata::Sheet {
                name,
                visibility: SpreadsheetSheetVisibility::VeryHidden,
                ..
            }) if name == "Notes"
        )));
        let after = archive_parts(&output).unwrap();
        assert_eq!(before["xl/worksheets/sheet1.xml"], after["xl/worksheets/sheet1.xml"]);
        assert_eq!(before["xl/worksheets/sheet2.xml"], after["xl/worksheets/sheet2.xml"]);
    }

    #[test]
    fn inspect_constraints_sees_protection_and_validation() {
        let bytes = fixture();
        let constraints = xlsx_inspect_workbook_constraints(&bytes).unwrap();
        assert_eq!(constraints.sheets.len(), 1);
        assert_eq!(constraints.sheets[0].name, "Locked");
        assert_eq!(constraints.sheets[0].visibility, SpreadsheetSheetVisibility::VeryHidden);
        assert_eq!(constraints.sheets[0].data_validation_count, 1);
        let protected = xlsx_build(&XlsxBuildWorkbook {
            sheets: vec![XlsxBuildSheet {
                name: "Locked".into(),
                protected: true,
                validations: vec![XlsxBuildValidation {
                    sqref: "A1".into(),
                    formula: "\"Yes,No\"".into(),
                }],
                ..Default::default()
            }],
            ..Default::default()
        })
        .unwrap();
        let constraints = xlsx_inspect_workbook_constraints(&protected).unwrap();
        assert!(constraints.sheets[0].protected);
        assert!(constraints.sheets[0].data_validation_count >= 1);
    }

    #[test]
    fn inspect_formulas_lists_cells_and_honours_range_and_cap() {
        let bytes = fixture();
        let all = xlsx_inspect_formulas(&bytes, None, None, 0).unwrap();
        assert_eq!(
            all,
            vec![
                XlsxFormulaInspection {
                    sheet: "Locked".into(),
                    address: "A1".into(),
                    formula: "1+2".into(),
                },
                XlsxFormulaInspection {
                    sheet: "Locked".into(),
                    address: "B2".into(),
                    formula: "A2".into(),
                },
            ]
        );
        let ranged = xlsx_inspect_formulas(&bytes, Some("Locked"), Some("B2"), 50).unwrap();
        assert_eq!(ranged.len(), 1);
        assert_eq!(ranged[0].address, "B2");
        let capped = xlsx_inspect_formulas(&bytes, None, None, 1).unwrap();
        assert_eq!(capped.len(), 1);
        assert_eq!(capped[0].address, "A1");
        assert!(xlsx_inspect_formulas(b"not-an-xlsx", None, None, 0).is_err());
    }

    #[test]
    fn inspect_and_visibility_reject_malformed_bytes() {
        assert!(xlsx_inspect_workbook_constraints(b"not-an-xlsx").is_err());
        let locator = SourceLocator {
            format: "xlsx".into(),
            kind: SourceNodeKind::Sheet,
            part: "xl/worksheets/sheet1.xml".into(),
            native_id: None,
            native_name: Some("Missing".into()),
            path: vec![0],
        };
        assert!(
            xlsx_set_sheet_visibility(b"not-an-xlsx", &locator, SpreadsheetSheetVisibility::Hidden)
                .is_err()
        );
    }

    #[test]
    fn build_list_validation_is_counted_by_inspect() {
        let bytes = xlsx_build(&XlsxBuildWorkbook {
            sheets: vec![XlsxBuildSheet {
                name: "Choices".into(),
                validations: vec![XlsxBuildValidation {
                    sqref: "B2:B10".into(),
                    formula: "Choices!$A$1:$A$3".into(),
                }],
                ..Default::default()
            }],
            ..Default::default()
        })
        .unwrap();
        let constraints = xlsx_inspect_workbook_constraints(&bytes).unwrap();
        assert!(constraints.sheets[0].data_validation_count >= 1);
    }
}
