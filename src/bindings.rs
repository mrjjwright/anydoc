//! Behaviour every language binding shares.
//!
//! The Node (napi) and WebAssembly (wasm-bindgen) packages are type
//! conversion only. Everything a caller can observe that is not already in
//! the core API lives here, so both packages answer identically:
//!
//! - the opaque source-locator token: the durable mutation address Glinda
//!   stores in content-model node keys,
//! - the stable spelling of every enum a locator or its evidence carries,
//! - [`apply_edits`]: the ordered edit transaction, its structural-edit-last
//!   rule, and the XLSX cell-edit coalescing that keeps a run of cell edits
//!   to one archive pass.

use base64::{Engine as _, engine::general_purpose::URL_SAFE_NO_PAD};
use serde::{Deserialize, Serialize};

use crate::ConvertError;
use crate::model;
use crate::spreadsheet;

/// Why an edit transaction or a locator could not be accepted.
///
/// The two variants are reported differently on purpose. A [`Request`]
/// message is the whole message a caller sees, because the caller's own
/// request was wrong. A [`Convert`] error is a core conversion failure and
/// carries its `ConvertError` code the way every other core call does.
///
/// [`Request`]: BindingError::Request
/// [`Convert`]: BindingError::Convert
#[derive(Debug)]
pub enum BindingError {
    /// The request itself was wrong: a missing field, an unknown operation,
    /// an unreadable locator token, or an edit order that cannot be trusted.
    Request(String),
    /// The core refused or failed the operation.
    Convert(ConvertError),
}

impl std::fmt::Display for BindingError {
    fn fmt(&self, f: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        match self {
            BindingError::Request(message) => f.write_str(message),
            BindingError::Convert(error) => write!(f, "{}: {error}", error.code()),
        }
    }
}

impl std::error::Error for BindingError {}

impl From<ConvertError> for BindingError {
    fn from(error: ConvertError) -> Self {
        BindingError::Convert(error)
    }
}

fn request<T>(message: impl Into<String>) -> Result<T, BindingError> {
    Err(BindingError::Request(message.into()))
}

/// Stable name of a source-node kind, as it appears in a locator token and
/// on the `kind` field the bindings publish.
pub fn source_node_kind_name(kind: model::SourceNodeKind) -> &'static str {
    match kind {
        model::SourceNodeKind::PackagePart => "packagePart",
        model::SourceNodeKind::Style => "style",
        model::SourceNodeKind::SectionProperties => "sectionProperties",
        model::SourceNodeKind::Unknown => "unknown",
        model::SourceNodeKind::Workbook => "workbook",
        model::SourceNodeKind::Sheet => "sheet",
        model::SourceNodeKind::Cell => "cell",
        model::SourceNodeKind::Column => "column",
        model::SourceNodeKind::DefinedName => "definedName",
        model::SourceNodeKind::Table => "table",
        model::SourceNodeKind::Row => "row",
        model::SourceNodeKind::TableCell => "tableCell",
        model::SourceNodeKind::Slide => "slide",
        model::SourceNodeKind::Image => "image",
        model::SourceNodeKind::Notes => "notes",
        model::SourceNodeKind::Shape => "shape",
        model::SourceNodeKind::TextBody => "textBody",
        model::SourceNodeKind::Paragraph => "paragraph",
        model::SourceNodeKind::Run => "run",
        model::SourceNodeKind::Chart => "chart",
    }
}

/// The source-node kind a stable name selects.
pub fn source_node_kind_from_name(kind: &str) -> Result<model::SourceNodeKind, BindingError> {
    Ok(match kind {
        "packagePart" => model::SourceNodeKind::PackagePart,
        "style" => model::SourceNodeKind::Style,
        "sectionProperties" => model::SourceNodeKind::SectionProperties,
        "unknown" => model::SourceNodeKind::Unknown,
        "workbook" => model::SourceNodeKind::Workbook,
        "sheet" => model::SourceNodeKind::Sheet,
        "cell" => model::SourceNodeKind::Cell,
        "column" => model::SourceNodeKind::Column,
        "definedName" => model::SourceNodeKind::DefinedName,
        "table" => model::SourceNodeKind::Table,
        "row" => model::SourceNodeKind::Row,
        "tableCell" => model::SourceNodeKind::TableCell,
        "slide" => model::SourceNodeKind::Slide,
        "image" => model::SourceNodeKind::Image,
        "notes" => model::SourceNodeKind::Notes,
        "shape" => model::SourceNodeKind::Shape,
        "textBody" => model::SourceNodeKind::TextBody,
        "paragraph" => model::SourceNodeKind::Paragraph,
        "run" => model::SourceNodeKind::Run,
        "chart" => model::SourceNodeKind::Chart,
        _ => return request(format!("unknown source locator kind: {kind}")),
    })
}

/// Normalized text stream name, spelled exactly as the previous
/// `format!("{:?}", role).to_ascii_lowercase()` spelled it.
pub fn normalized_text_role_name(role: model::NormalizedTextRole) -> &'static str {
    match role {
        model::NormalizedTextRole::Content => "content",
        model::NormalizedTextRole::ListLabel => "listlabel",
    }
}

/// Synthetic-text reason name, spelled exactly as the previous
/// `format!("{kind:?}").to_ascii_lowercase()` spelled it.
pub fn synthetic_text_kind_name(kind: model::SyntheticTextKind) -> &'static str {
    match kind {
        model::SyntheticTextKind::ListLabel => "listlabel",
        model::SyntheticTextKind::HeadingNumber => "headingnumber",
    }
}

/// Loss class name, spelled exactly as the previous
/// `format!("{:?}", loss.kind).to_ascii_lowercase()` spelled it.
pub fn source_loss_kind_name(kind: model::SourceLossKind) -> &'static str {
    match kind {
        model::SourceLossKind::Flattened => "flattened",
        model::SourceLossKind::Skipped => "skipped",
        model::SourceLossKind::Partial => "partial",
    }
}

/// Stable name of a worksheet's visibility.
pub fn sheet_visibility_name(value: model::SpreadsheetSheetVisibility) -> &'static str {
    match value {
        model::SpreadsheetSheetVisibility::Visible => "visible",
        model::SpreadsheetSheetVisibility::Hidden => "hidden",
        model::SpreadsheetSheetVisibility::VeryHidden => "veryHidden",
        model::SpreadsheetSheetVisibility::Unknown => "unknown",
    }
}

/// The visibility a stable name selects. `None` means the default, `visible`.
pub fn sheet_visibility_from_name(
    value: Option<&str>,
) -> Result<model::SpreadsheetSheetVisibility, BindingError> {
    Ok(match value.unwrap_or("visible") {
        "visible" => model::SpreadsheetSheetVisibility::Visible,
        "hidden" => model::SpreadsheetSheetVisibility::Hidden,
        "veryHidden" => model::SpreadsheetSheetVisibility::VeryHidden,
        other => return request(format!("unknown XLSX sheet visibility: {other}")),
    })
}

/// Stable name of a spreadsheet cell's value type.
pub fn spreadsheet_value_type_name(value: model::SpreadsheetValueType) -> &'static str {
    match value {
        model::SpreadsheetValueType::Empty => "empty",
        model::SpreadsheetValueType::String => "string",
        model::SpreadsheetValueType::Float => "float",
        model::SpreadsheetValueType::Integer => "integer",
        model::SpreadsheetValueType::Boolean => "boolean",
        model::SpreadsheetValueType::Error => "error",
        model::SpreadsheetValueType::DateTime => "dateTime",
        model::SpreadsheetValueType::DateTimeIso => "dateTimeIso",
        model::SpreadsheetValueType::DurationIso => "durationIso",
    }
}

#[derive(Deserialize)]
struct LocatorToken {
    v: u32,
    format: String,
    part: String,
    kind: String,
    native_id: Option<String>,
    native_name: Option<String>,
    path: Vec<u32>,
}

/// Borrowed mirror of [`LocatorToken`]. Field names, order and JSON shapes are
/// identical, so the encoded token stays byte-for-byte what the owned struct
/// produced while the locator is no longer cloned once per node.
#[derive(Serialize)]
struct LocatorTokenRef<'a> {
    v: u32,
    format: &'a str,
    part: &'a str,
    kind: &'a str,
    native_id: Option<&'a str>,
    native_name: Option<&'a str>,
    path: &'a [u32],
}

/// Encode a locator as the versioned opaque token callers store and return.
///
/// The wire format is contract-critical: Glinda keys durable content-model
/// nodes by it. One allocation per locator, and nothing else per locator.
pub fn encode_locator(value: &model::SourceLocator) -> String {
    let token = LocatorTokenRef {
        v: 1,
        format: &value.format,
        part: &value.part,
        kind: source_node_kind_name(value.kind),
        native_id: value.native_id.as_deref(),
        native_name: value.native_name.as_deref(),
        path: &value.path,
    };
    URL_SAFE_NO_PAD.encode(serde_json::to_vec(&token).expect("locator token is serializable"))
}

/// Recover the locator an opaque token addresses.
pub fn decode_locator(opaque: &str) -> Result<model::SourceLocator, BindingError> {
    let bytes = URL_SAFE_NO_PAD
        .decode(opaque)
        .map_err(|_| BindingError::Request("invalid source locator token".into()))?;
    let token: LocatorToken = serde_json::from_slice(&bytes)
        .map_err(|_| BindingError::Request("invalid source locator token".into()))?;
    if token.v != 1 {
        return request(format!("unsupported source locator version: {}", token.v));
    }
    Ok(model::SourceLocator {
        format: token.format,
        part: token.part,
        kind: source_node_kind_from_name(&token.kind)?,
        native_id: token.native_id,
        native_name: token.native_name,
        path: token.path,
    })
}

/// One image and its caption, for `docxExpandImageCaptionPairs`.
#[derive(Debug, Clone, Default)]
pub struct ImageCaptionItem {
    /// Replacement image bytes.
    pub image: Vec<u8>,
    /// Caption text for the paragraph beneath it.
    pub caption: String,
}

/// One `paraId` and the text the cloned paragraph carries.
#[derive(Debug, Clone, Default)]
pub struct ParagraphValue {
    /// Fresh, unused `w14:paraId`.
    pub para_id: String,
    /// Paragraph text.
    pub text: String,
}

/// Categories and values of one chart series.
#[derive(Debug, Clone, Default)]
pub struct ChartSeriesFill {
    /// Series name.
    pub name: String,
    /// One value per category.
    pub values: Vec<f64>,
}

/// One edit in an ordered transaction. `operation` selects the fields used.
/// Locators are the opaque tokens source evidence produced, copied unchanged.
#[derive(Debug, Clone, Default)]
pub struct BatchEdit {
    /// Operation name, e.g. `xlsxSetString`.
    pub operation: String,
    /// Primary target.
    pub locator: Option<model::SourceLocator>,
    /// Group members, for the group expansions.
    pub locators: Option<Vec<model::SourceLocator>>,
    /// Replacement text, or a formula for `xlsxSetFormula`.
    pub text: Option<String>,
    /// Exact text a tracked replacement replaces.
    pub original: Option<String>,
    /// Reviewer identity for a tracked replacement.
    pub author: Option<String>,
    /// Reviewer date for a tracked replacement.
    pub date: Option<String>,
    /// Paragraph lines.
    pub lines: Option<Vec<String>>,
    /// Numbering or outline level.
    pub level: Option<u32>,
    /// Hidden state.
    pub hidden: Option<bool>,
    /// Replacement image bytes.
    pub replacement: Option<Vec<u8>>,
    /// Latin typeface name.
    pub latin: Option<String>,
    /// East Asian typeface name.
    pub east_asian: Option<String>,
    /// Geometry expansion percentage.
    pub percent: Option<f64>,
    /// Fresh `w14:paraId` for an inserted paragraph.
    pub para_id: Option<String>,
    /// Fresh slide id for a duplicated slide.
    pub new_slide_id: Option<String>,
    /// One-based position for a duplicated slide.
    pub new_slide_number: Option<u32>,
    /// Numeric cell value.
    pub number: Option<f64>,
    /// Boolean cell value.
    pub boolean: Option<bool>,
    /// Row cell texts; `None` leaves a cell untouched.
    pub cells: Option<Vec<Option<String>>>,
    /// Rows the addressed group is made of.
    pub member_rows: Option<Vec<u32>>,
    /// Replacement rows.
    pub rows: Option<Vec<Vec<Option<String>>>>,
    /// Replacement paragraphs.
    pub values: Option<Vec<ParagraphValue>>,
    /// Replacement image and caption pairs.
    pub items: Option<Vec<ImageCaptionItem>>,
    /// Texts that end a `docxDeleteBetween` range.
    pub end_texts: Option<Vec<String>>,
    /// Heading style that bounds a section delete.
    pub heading_style: Option<String>,
    /// Fresh `w14:paraId`s for cloned paragraphs, in source order.
    pub para_ids: Option<Vec<String>>,
    /// A1 address, for `xlsxSetStringAt`.
    pub address: Option<String>,
    /// New table reference, for `xlsxResizeTable`.
    pub reference: Option<String>,
    /// Chart categories.
    pub categories: Option<Vec<String>>,
    /// Chart series.
    pub series: Option<Vec<ChartSeriesFill>>,
}

fn required<T>(value: Option<T>, field: &str, operation: &str) -> Result<T, BindingError> {
    value.ok_or_else(|| BindingError::Request(format!("{operation} requires {field}")))
}

/// Whether an operation can invalidate source-order paths of later locators.
pub fn is_structural_operation(operation: &str) -> bool {
    matches!(
        operation,
        "docxDeleteParagraph"
            | "docxDeleteSection"
            | "docxDeleteBetween"
            | "docxInsertParagraphAfter"
            | "docxExpandTableRowGroup"
            | "docxExpandParagraphGroup"
            | "docxExpandImageCaptionPairs"
            | "pptxDuplicateSlide"
    )
}

/// XLSX cell operations a whole consecutive run crosses the archive once
/// through [`spreadsheet::xlsx_batch_edit`].
///
/// Every other operation kind still round-trips the package once per edit,
/// because the core exposes no batch primitive for it:
///
/// - all `docx*` operations (`docx_replace_run_text`, `docx_replace_paragraph_marked`,
///   `docx_set_paragraph_level`, `docx_replace_image`, `docx_fill_table_row_cells`
///   and the structural deletes, inserts and expansions). `docx_expand_paragraph_group`,
///   `docx_expand_table_row_group` and `docx_expand_image_caption_pairs` are each already
///   internally batched over their own items, so one call covers many paragraphs, rows or
///   image/caption pairs.
/// - all `pptx*` operations.
/// - `xlsxResizeTable` and `xlsxSetSheetHidden`, which rewrite a table or the
///   workbook part rather than worksheet cells.
pub fn is_xlsx_cell_batchable(operation: &str) -> bool {
    matches!(
        operation,
        "xlsxSetString"
            | "xlsxSetNumber"
            | "xlsxSetBoolean"
            | "xlsxSetFormula"
            | "xlsxClear"
            | "xlsxSetStringAt"
    )
}

/// Worksheet part plus A1 address a batchable XLSX cell edit addresses.
///
/// The checks and their messages match the ones `xlsx_edit_cell` and
/// `xlsx_edit_cell_at` apply, so a rejected locator is rejected the same way.
fn xlsx_cell_target(
    operation: &str,
    locator: model::SourceLocator,
    address: Option<String>,
) -> Result<(model::SourceLocator, String), BindingError> {
    let creating = operation == "xlsxSetStringAt";
    if creating {
        if locator.format != "xlsx"
            || locator.kind != model::SourceNodeKind::Sheet
            || !locator.part.starts_with("xl/worksheets/")
        {
            return Err(BindingError::Convert(ConvertError::Unsupported(
                "cell creation requires a reader-produced XLSX sheet locator".into(),
            )));
        }
    } else {
        if locator.format != "xlsx" || locator.kind != model::SourceNodeKind::Cell {
            return Err(BindingError::Convert(ConvertError::Unsupported(
                "spreadsheet writing is available only for reader-produced XLSX cell locators"
                    .into(),
            )));
        }
        if locator.native_id.is_none() {
            return Err(BindingError::Convert(ConvertError::Malformed {
                part: None,
                detail: "XLSX cell locator has no A1 address".into(),
            }));
        }
        if !locator.part.starts_with("xl/worksheets/") {
            return Err(BindingError::Convert(ConvertError::Malformed {
                part: None,
                detail: "XLSX cell locator has no worksheet part".into(),
            }));
        }
    }
    let address = match address {
        Some(address) => address,
        None => locator.native_id.clone().expect("cell locator address checked above"),
    };
    let sheet = model::SourceLocator {
        format: locator.format,
        part: locator.part,
        kind: model::SourceNodeKind::Sheet,
        native_id: None,
        native_name: None,
        path: Vec::new(),
    };
    Ok((sheet, address))
}

/// Convert one batchable XLSX cell edit into its core batch item.
fn xlsx_batch_item(
    operation: &str,
    edit: BatchEdit,
) -> Result<spreadsheet::XlsxBatchCellEdit, BindingError> {
    use spreadsheet::{XlsxCellEdit, XlsxValue};
    let locator = required(edit.locator, "locator", operation)?;
    let address = if operation == "xlsxSetStringAt" {
        Some(required(edit.address, "address", operation)?)
    } else {
        None
    };
    let (sheet, address) = xlsx_cell_target(operation, locator, address)?;
    let cell_edit = match operation {
        "xlsxSetString" | "xlsxSetStringAt" => {
            XlsxCellEdit::SetValue(XlsxValue::String(required(edit.text, "text", operation)?))
        }
        "xlsxSetNumber" => {
            XlsxCellEdit::SetValue(XlsxValue::Number(required(edit.number, "number", operation)?))
        }
        "xlsxSetBoolean" => XlsxCellEdit::SetValue(XlsxValue::Boolean(required(
            edit.boolean,
            "boolean",
            operation,
        )?)),
        "xlsxSetFormula" => XlsxCellEdit::SetFormula(required(edit.text, "text", operation)?),
        _ => XlsxCellEdit::Clear,
    };
    Ok(spreadsheet::XlsxBatchCellEdit {
        sheet,
        address,
        edit: cell_edit,
        fill_color: None,
        wrap_text: false,
    })
}

/// Commit every accumulated XLSX cell edit in one archive pass.
fn flush_xlsx_cells(
    current: &mut Vec<u8>,
    pending: &mut Vec<spreadsheet::XlsxBatchCellEdit>,
    preservation: &mut Vec<spreadsheet::PreservationEntry>,
) -> Result<(), BindingError> {
    if pending.is_empty() {
        return Ok(());
    }
    let value = spreadsheet::xlsx_batch_edit(current, pending, &[])?;
    *current = value.0;
    *preservation = value.1.entries;
    pending.clear();
    Ok(())
}

/// Apply edits in the supplied order. A structural edit must be the final edit:
/// it can invalidate source-order paths, so accepting a later locator would be
/// pretending stale evidence was safe.
///
/// A run of consecutive XLSX cell edits crosses the archive once. Runs are
/// consecutive only, so the supplied order still decides the result.
pub fn apply_edits(
    bytes: &[u8],
    edits: Vec<BatchEdit>,
) -> Result<(Vec<u8>, Vec<spreadsheet::PreservationEntry>), BindingError> {
    let mut current = bytes.to_vec();
    let mut preservation = Vec::new();
    let mut pending: Vec<spreadsheet::XlsxBatchCellEdit> = Vec::new();
    let edit_count = edits.len();
    for (index, mut edit) in edits.into_iter().enumerate() {
        let operation = std::mem::take(&mut edit.operation);
        if is_structural_operation(&operation) && index + 1 != edit_count {
            return request(format!(
                "stale locator risk: structural edit {operation} at index {index} must be final"
            ));
        }
        if is_xlsx_cell_batchable(&operation) {
            pending.push(xlsx_batch_item(&operation, edit)?);
            continue;
        }
        flush_xlsx_cells(&mut current, &mut pending, &mut preservation)?;
        let locator = || -> Result<model::SourceLocator, BindingError> {
            required(edit.locator.clone(), "locator", &operation)
        };
        let docx = operation.starts_with("docx");
        if docx {
            preservation.clear();
        }
        current = match operation.as_str() {
            "docxReplaceRunText" => crate::docx_replace_run_text(
                &current,
                &locator()?,
                &required(edit.text, "text", &operation)?,
            )?,
            "docxReplaceParagraphMarked" => crate::docx_replace_paragraph_marked(
                &current,
                &locator()?,
                &required(edit.text, "text", &operation)?,
            )?,
            "docxTrackParagraphReplacement" => crate::docx_track_paragraph_replacement(
                &current,
                &locator()?,
                &required(edit.original, "original", &operation)?,
                &required(edit.text, "text", &operation)?,
                &required(edit.author, "author", &operation)?,
                &required(edit.date, "date", &operation)?,
            )?,
            "docxAcceptAllTrackedChanges" => crate::docx_accept_all_tracked_changes(&current)?,
            "docxRejectAllTrackedChanges" => crate::docx_reject_all_tracked_changes(&current)?,
            "docxDeleteParagraph" => crate::docx_delete_paragraph(&current, &locator()?)?,
            "docxDeleteSection" => crate::docx_delete_section(
                &current,
                &locator()?,
                &required(edit.heading_style, "headingStyle", &operation)?,
            )?,
            "docxDeleteBetween" => crate::docx_delete_between(
                &current,
                &locator()?,
                &required(edit.end_texts, "endTexts", &operation)?,
                &required(edit.heading_style, "headingStyle", &operation)?,
            )?,
            "docxSetParagraphLevel" => crate::docx_set_paragraph_level(
                &current,
                &locator()?,
                required(edit.level, "level", &operation)?,
            )?,
            "docxInsertParagraphAfter" => crate::docx_insert_paragraph_after(
                &current,
                &locator()?,
                &required(edit.para_id, "paraId", &operation)?,
                &required(edit.text, "text", &operation)?,
            )?,
            "docxReplaceImage" => crate::docx_replace_image(
                &current,
                &locator()?,
                &required(edit.replacement, "replacement", &operation)?,
            )?,
            "docxFillTableRowCells" => crate::docx_fill_table_row_cells(
                &current,
                &locator()?,
                &required(edit.cells, "cells", &operation)?,
            )?,
            "docxExpandTableRowGroup" => crate::docx_expand_table_row_group(
                &current,
                &locator()?,
                &required(edit.member_rows, "memberRows", &operation)?,
                &required(edit.rows, "rows", &operation)?,
                &required(edit.para_ids, "paraIds", &operation)?,
            )?,
            "docxExpandParagraphGroup" => {
                let locators = required(edit.locators, "locators", &operation)?;
                let values = required(edit.values, "values", &operation)?
                    .into_iter()
                    .map(|value| (value.para_id, value.text))
                    .collect::<Vec<_>>();
                crate::docx_expand_paragraph_group(&current, &locators, &values)?
            }
            "docxExpandImageCaptionPairs" => {
                let items = required(edit.items, "items", &operation)?
                    .into_iter()
                    .map(|item| (item.image, item.caption))
                    .collect::<Vec<_>>();
                crate::docx_expand_image_caption_pairs(
                    &current,
                    &locator()?,
                    &items,
                    &required(edit.para_ids, "paraIds", &operation)?,
                )?
            }
            "pptxReplaceParagraphText" => {
                let value = crate::presentation::pptx_replace_paragraph_text(
                    &current,
                    &locator()?,
                    &required(edit.text, "text", &operation)?,
                )?;
                preservation = value.1.entries;
                value.0
            }
            "pptxReplaceText" => {
                let value = crate::presentation::pptx_replace_text(
                    &current,
                    &locator()?,
                    &required(edit.lines, "lines", &operation)?,
                )?;
                preservation = value.1.entries;
                value.0
            }
            "pptxSetParagraphLevel" => {
                let value = crate::presentation::pptx_set_paragraph_level(
                    &current,
                    &locator()?,
                    required(edit.level, "level", &operation)?,
                )?;
                preservation = value.1.entries;
                value.0
            }
            "pptxReplaceImage" => {
                let value = crate::presentation::pptx_replace_image(
                    &current,
                    &locator()?,
                    &required(edit.replacement, "replacement", &operation)?,
                )?;
                preservation = value.1.entries;
                value.0
            }
            "pptxSetNotes" => {
                let value = crate::presentation::pptx_set_notes(
                    &current,
                    &locator()?,
                    &required(edit.lines, "lines", &operation)?,
                )?;
                preservation = value.1.entries;
                value.0
            }
            "pptxSetSlideHidden" => {
                let value = crate::presentation::pptx_set_slide_hidden(
                    &current,
                    &locator()?,
                    required(edit.hidden, "hidden", &operation)?,
                )?;
                preservation = value.1.entries;
                value.0
            }
            "pptxSetShapeHidden" => {
                let value = crate::presentation::pptx_set_shape_hidden(
                    &current,
                    &locator()?,
                    required(edit.hidden, "hidden", &operation)?,
                )?;
                preservation = value.1.entries;
                value.0
            }
            "pptxSetFonts" => {
                let value = crate::presentation::pptx_set_fonts(
                    &current,
                    &locator()?,
                    edit.latin.as_deref(),
                    edit.east_asian.as_deref(),
                )?;
                preservation = value.1.entries;
                value.0
            }
            "pptxSetTextAutofit" => {
                let value = crate::presentation::pptx_set_text_autofit(&current, &locator()?)?;
                preservation = value.1.entries;
                value.0
            }
            "pptxExpandShapeGeometry" => {
                let value = crate::presentation::pptx_expand_shape_geometry(
                    &current,
                    &locator()?,
                    required(edit.percent, "percent", &operation)?,
                )?;
                preservation = value.1.entries;
                value.0
            }
            "pptxClearCharacterSpacing" => {
                let value =
                    crate::presentation::pptx_clear_character_spacing(&current, &locator()?)?;
                preservation = value.1.entries;
                value.0
            }
            "pptxDuplicateSlide" => {
                let value = crate::presentation::pptx_duplicate_slide(
                    &current,
                    &locator()?,
                    &required(edit.new_slide_id, "newSlideId", &operation)?,
                    required(edit.new_slide_number, "newSlideNumber", &operation)?,
                )?;
                preservation = value.1.entries;
                value.0
            }
            "pptxFillChart" => {
                let series = required(edit.series, "series", &operation)?
                    .into_iter()
                    .map(|one| crate::presentation::PptxChartSeriesFill {
                        name: one.name,
                        values: one.values,
                    })
                    .collect::<Vec<_>>();
                let value = crate::presentation::pptx_fill_chart(
                    &current,
                    &locator()?,
                    &required(edit.categories, "categories", &operation)?,
                    &series,
                )?;
                preservation = value.1.entries;
                value.0
            }
            "pptxReplaceChartText" => {
                let value = crate::presentation::pptx_replace_chart_text(
                    &current,
                    &locator()?,
                    &required(edit.text, "text", &operation)?,
                )?;
                preservation = value.1.entries;
                value.0
            }
            "xlsxResizeTable" => {
                let value = spreadsheet::xlsx_resize_table(
                    &current,
                    &locator()?,
                    &required(edit.reference, "reference", &operation)?,
                )?;
                preservation = value.1.entries;
                value.0
            }
            "xlsxSetSheetHidden" => {
                let visibility = if let Some(text) = edit.text {
                    sheet_visibility_from_name(Some(&text))?
                } else if required(edit.hidden, "hidden", &operation)? {
                    model::SpreadsheetSheetVisibility::Hidden
                } else {
                    model::SpreadsheetSheetVisibility::Visible
                };
                let value =
                    spreadsheet::xlsx_set_sheet_visibility(&current, &locator()?, visibility)?;
                preservation = value.1.entries;
                value.0
            }
            _ => {
                return request(format!("unknown batch edit operation: {operation}"));
            }
        };
    }
    flush_xlsx_cells(&mut current, &mut pending, &mut preservation)?;
    Ok((current, preservation))
}

#[cfg(test)]
mod tests {
    //! Cost proofs for the two hot paths every binding shares.
    //!
    //! * `batched_cell_edits_stay_proportional` doubles the edit count and
    //!   fails when a doubling costs more than 2.5x. A batch crosses the
    //!   archive once, so the added cost is the cells, not the package.
    //! * `a_batch_costs_far_less_than_single_edit_round_trips` measures the
    //!   same edits one call at a time and holds the batch well under them.
    //! * `many_cell_edits_apply_within_a_bounded_time` gives 20,000 edits a
    //!   single-digit-second budget on a worker thread and ends the run after
    //!   at most 20 seconds rather than leaving a runaway edit burning a core.
    //! * `projection_names_keep_their_previous_spelling` and
    //!   `locator_tokens_keep_their_wire_format` pin the allocation-free
    //!   projection boundary to the strings it replaced.

    use super::*;
    use std::sync::{Mutex, MutexGuard, mpsc};
    use std::time::{Duration, Instant};

    /// The hard stop: a run still going after this is abandoned and the
    /// process ends.
    const KILL_AFTER: Duration = Duration::from_secs(20);

    /// Held for the length of every timed run. Tests in one binary run in
    /// parallel by default, and two runs racing for the same cores measure
    /// each other rather than the code.
    static TIMED: Mutex<()> = Mutex::new(());

    fn timed() -> MutexGuard<'static, ()> {
        TIMED.lock().unwrap_or_else(|poisoned| poisoned.into_inner())
    }

    /// A workbook of `rows` x `columns` filled string cells: the shape a
    /// template population edits, and big enough that re-crossing the archive
    /// per edit is visible.
    fn workbook(rows: usize, columns: usize) -> Vec<u8> {
        use spreadsheet::{XlsxBuildCell, XlsxBuildSheet, XlsxBuildWorkbook, XlsxValue};
        let rows = (0..rows)
            .map(|row| {
                (0..columns)
                    .map(|column| XlsxBuildCell {
                        value: Some(XlsxValue::String(format!("r{row}c{column}"))),
                        ..XlsxBuildCell::default()
                    })
                    .collect()
            })
            .collect();
        spreadsheet::xlsx_build(&XlsxBuildWorkbook {
            sheets: vec![XlsxBuildSheet { name: "Data".into(), rows, ..XlsxBuildSheet::default() }],
            styles: Vec::new(),
        })
        .expect("the generated workbook is valid")
    }

    /// Every cell locator of the first worksheet, in source order, as the
    /// opaque tokens a caller would hand back.
    fn cell_locators(bytes: &[u8]) -> Vec<String> {
        crate::to_document_with_source(bytes, Some(crate::Format::Excel))
            .expect("the generated workbook parses")
            .source
            .nodes
            .into_iter()
            .filter(|node| {
                node.locator.kind == model::SourceNodeKind::Cell
                    && node.locator.part == "xl/worksheets/sheet1.xml"
            })
            .map(|node| encode_locator(&node.locator))
            .collect()
    }

    fn set_string(opaque: &str, text: &str) -> BatchEdit {
        BatchEdit {
            operation: "xlsxSetString".into(),
            locator: Some(decode_locator(opaque).expect("the token round-trips")),
            text: Some(text.into()),
            ..BatchEdit::default()
        }
    }

    /// The A1 address of a cell locator, read back through the opaque token.
    fn address(opaque: &str) -> String {
        decode_locator(opaque)
            .expect("the token round-trips")
            .native_id
            .expect("a cell locator carries its address")
    }

    /// The raw value the reopened workbook holds at each address.
    fn values(bytes: &[u8]) -> std::collections::BTreeMap<String, String> {
        crate::to_document_with_source(bytes, Some(crate::Format::Excel))
            .expect("the edited workbook parses")
            .source
            .nodes
            .into_iter()
            .filter_map(|node| {
                if node.locator.kind != model::SourceNodeKind::Cell {
                    return None;
                }
                let address = node.locator.native_id?;
                match node.metadata? {
                    model::SourceMetadata::Cell(cell) => Some((address, cell.raw_value)),
                    _ => None,
                }
            })
            .collect()
    }

    /// Apply `count` string edits as one batch, returning how long that took.
    /// The caller holds [`TIMED`].
    fn batch(bytes: &[u8], locators: &[String], count: usize) -> Duration {
        let edits: Vec<BatchEdit> = locators
            .iter()
            .take(count)
            .enumerate()
            .map(|(index, opaque)| set_string(opaque, &format!("edited {index}")))
            .collect();
        let started = Instant::now();
        let (output, _) = apply_edits(bytes, edits).expect("the batch applies");
        let elapsed = started.elapsed();
        assert!(!output.is_empty());
        elapsed
    }

    #[test]
    fn a_batch_matches_applying_the_same_edits_one_call_at_a_time() {
        let input = workbook(20, 8);
        let locators = cell_locators(&input);
        assert!(locators.len() >= 160);

        let batched = {
            let edits = locators
                .iter()
                .take(40)
                .enumerate()
                .map(|(index, opaque)| set_string(opaque, &format!("edited {index}")))
                .collect();
            apply_edits(&input, edits).expect("the batch applies").0
        };

        let mut sequential = input.clone();
        for (index, opaque) in locators.iter().take(40).enumerate() {
            let target = decode_locator(opaque).expect("the token round-trips");
            sequential = spreadsheet::xlsx_edit_cell(
                &sequential,
                &target,
                spreadsheet::XlsxCellEdit::SetValue(spreadsheet::XlsxValue::String(format!(
                    "edited {index}"
                ))),
            )
            .expect("the single edit applies")
            .0;
        }

        assert_eq!(values(&batched), values(&sequential));
    }

    #[test]
    fn a_batch_keeps_the_last_edit_for_a_repeated_address() {
        let input = workbook(4, 4);
        let locators = cell_locators(&input);
        let first = locators[0].clone();
        let (output, _) =
            apply_edits(&input, vec![set_string(&first, "first"), set_string(&first, "last")])
                .expect("the batch applies");
        assert_eq!(values(&output).get(&address(&first)).map(String::as_str), Some("last"));
    }

    #[test]
    fn a_run_of_cell_edits_is_only_batched_while_it_is_consecutive() {
        // A non-batchable edit between two cell edits splits the run, so the
        // supplied order still decides the result.
        let input = workbook(4, 4);
        let locators = cell_locators(&input);
        let first = locators[0].clone();
        let sheet = crate::to_document_with_source(&input, Some(crate::Format::Excel))
            .expect("the generated workbook parses")
            .source
            .nodes
            .into_iter()
            .find(|node| node.locator.kind == model::SourceNodeKind::Sheet)
            .expect("the workbook has a sheet")
            .locator;
        let hide = BatchEdit {
            operation: "xlsxSetSheetHidden".into(),
            locator: Some(sheet),
            hidden: Some(false),
            ..BatchEdit::default()
        };
        let (output, _) = apply_edits(
            &input,
            vec![set_string(&first, "before"), hide, set_string(&first, "after")],
        )
        .expect("the split batch applies");
        assert_eq!(values(&output).get(&address(&first)).map(String::as_str), Some("after"));
    }

    #[test]
    fn a_structural_edit_must_be_the_final_edit() {
        let input = workbook(4, 4);
        let locators = cell_locators(&input);
        let delete = BatchEdit {
            operation: "docxDeleteParagraph".into(),
            locator: Some(decode_locator(&locators[0]).expect("the token round-trips")),
            ..BatchEdit::default()
        };
        let error = apply_edits(&input, vec![delete, set_string(&locators[0], "after")])
            .expect_err("a structural edit before another edit is refused");
        assert_eq!(
            error.to_string(),
            "stale locator risk: structural edit docxDeleteParagraph at index 0 must be final"
        );
    }

    #[test]
    fn projection_names_keep_their_previous_spelling() {
        // The previous boundary spelled these with a per-item `format!` plus
        // `to_ascii_lowercase`. The static names must read the same.
        for role in [model::NormalizedTextRole::Content, model::NormalizedTextRole::ListLabel] {
            assert_eq!(normalized_text_role_name(role), format!("{role:?}").to_ascii_lowercase());
        }
        for kind in [model::SyntheticTextKind::ListLabel, model::SyntheticTextKind::HeadingNumber] {
            assert_eq!(synthetic_text_kind_name(kind), format!("{kind:?}").to_ascii_lowercase());
        }
        for kind in [
            model::SourceLossKind::Flattened,
            model::SourceLossKind::Skipped,
            model::SourceLossKind::Partial,
        ] {
            assert_eq!(source_loss_kind_name(kind), format!("{kind:?}").to_ascii_lowercase());
        }
    }

    #[test]
    fn locator_tokens_keep_their_wire_format() {
        let locator = model::SourceLocator {
            format: "docx".into(),
            part: "word/document.xml".into(),
            kind: model::SourceNodeKind::Run,
            native_id: Some("A1".into()),
            native_name: None,
            path: vec![3, 7],
        };
        let opaque = encode_locator(&locator);
        let json = URL_SAFE_NO_PAD.decode(&opaque).expect("the token is base64");
        assert_eq!(
            String::from_utf8(json).expect("the token is JSON"),
            r#"{"v":1,"format":"docx","part":"word/document.xml","kind":"run","native_id":"A1","native_name":null,"path":[3,7]}"#
        );
        let decoded = decode_locator(&opaque).expect("the token round-trips");
        assert_eq!(decoded.format, locator.format);
        assert_eq!(decoded.part, locator.part);
        assert_eq!(decoded.kind, locator.kind);
        assert_eq!(decoded.native_id, locator.native_id);
        assert_eq!(decoded.native_name, locator.native_name);
        assert_eq!(decoded.path, locator.path);
    }

    #[test]
    fn a_stale_locator_token_is_refused() {
        assert_eq!(
            decode_locator("not a token").expect_err("garbage is refused").to_string(),
            "invalid source locator token"
        );
        let future = URL_SAFE_NO_PAD.encode(
            br#"{"v":2,"format":"docx","part":"word/document.xml","kind":"run","native_id":null,"native_name":null,"path":[]}"#,
        );
        assert_eq!(
            decode_locator(&future).expect_err("a future version is refused").to_string(),
            "unsupported source locator version: 2"
        );
    }

    /// One locator per node, the shape the projection boundary crosses.
    fn locators(count: usize) -> Vec<model::SourceLocator> {
        (0..count)
            .map(|index| model::SourceLocator {
                format: "docx".into(),
                part: "word/document.xml".into(),
                kind: model::SourceNodeKind::Run,
                native_id: Some(format!("r{index}")),
                native_name: None,
                path: vec![index as u32 / 4, index as u32 % 4],
            })
            .collect()
    }

    #[test]
    fn locator_encoding_stays_proportional() {
        // The boundary allocates once per node by contract: the opaque token.
        // Nothing else may allocate per node, so doubling the node count must
        // stay under 2.5x.
        let counts = [50_000usize, 100_000, 200_000];
        let inputs: Vec<Vec<model::SourceLocator>> =
            counts.iter().map(|&count| locators(count)).collect();

        let mut best = vec![KILL_AFTER; counts.len()];
        for _ in 0..3 {
            for (index, input) in inputs.iter().enumerate() {
                let _timed = timed();
                let started = Instant::now();
                let mut bytes = 0usize;
                for locator in input {
                    bytes += encode_locator(locator).len()
                        + normalized_text_role_name(locator_role(locator)).len();
                }
                best[index] = best[index].min(started.elapsed());
                assert!(bytes > 0);
            }
        }

        let mut previous: Option<(usize, Duration)> = None;
        for (&count, &elapsed) in counts.iter().zip(&best) {
            println!(
                "{count} projected locators: {elapsed:?} ({:.3} us/locator)",
                elapsed.as_secs_f64() * 1e6 / count as f64
            );
            if let Some((small_count, small)) = previous {
                let growth = elapsed.as_secs_f64() / small.as_secs_f64();
                println!("{small_count} -> {count} locators: {growth:.2}x time");
                assert!(
                    growth < 2.5,
                    "doubling the locator count from {small_count} to {count} multiplied the \
                     time by {growth:.2}x ({small:?} -> {elapsed:?}); the per-node cost is rising"
                );
            }
            previous = Some((count, elapsed));
        }
    }

    /// Stand-in for the role a projection carries, so the naming call is
    /// measured alongside the encoding it sits next to.
    fn locator_role(locator: &model::SourceLocator) -> model::NormalizedTextRole {
        if locator.path.len().is_multiple_of(2) {
            model::NormalizedTextRole::Content
        } else {
            model::NormalizedTextRole::ListLabel
        }
    }

    /// How many locators the bounded-time proof projects.
    ///
    /// 2,000,000 is the real figure: the boundary a very large deck or
    /// workbook crosses in one parse, and what the release build is held to.
    ///
    /// An unoptimized build costs about thirteen times as much per locator, so
    /// the same wall-clock budget buys proportionally fewer of them. Holding a
    /// debug run to the release figure would only ever prove which machine ran
    /// it. The budget is not moved; the input is, so both profiles assert the
    /// same thing — the per-locator cost has not risen — against a number the
    /// profile can actually reach.
    const BOUNDED_LOCATORS: usize = if cfg!(debug_assertions) { 250_000 } else { 2_000_000 };

    #[test]
    fn many_locators_project_within_a_bounded_time() {
        let budget = Duration::from_secs(9);
        let count = BOUNDED_LOCATORS;
        let _timed = timed();
        let (tx, rx) = mpsc::channel();
        std::thread::spawn(move || {
            let input = locators(count);
            // The fastest of three, the way `package_cost_tests::fastest` in
            // `spreadsheet.rs` does it: one wall-clock reading on a shared
            // build machine measures the load as much as the code.
            let mut best = Duration::MAX;
            let mut bytes = 0usize;
            for _ in 0..3 {
                let started = Instant::now();
                bytes = input.iter().map(|one| encode_locator(one).len()).sum();
                best = best.min(started.elapsed());
            }
            let _ = tx.send((bytes, best));
        });
        let Ok((bytes, elapsed)) = rx.recv_timeout(KILL_AFTER) else {
            eprintln!("{count} locators did not project within {KILL_AFTER:?}; ending the run");
            std::process::exit(1);
        };
        println!(
            "{count} locators: {elapsed:?} ({bytes} token bytes, {:.3} us/locator)",
            elapsed.as_secs_f64() * 1e6 / count as f64
        );
        assert!(elapsed < budget, "{count} locators took {elapsed:?}, over the {budget:?} budget");
    }

    #[test]
    fn batched_cell_edits_stay_proportional() {
        let input = workbook(400, 20);
        let locators = cell_locators(&input);
        assert!(locators.len() >= 8_000);
        let counts = [1_000usize, 2_000, 4_000, 8_000];

        // The fastest reading per size over interleaved rounds. This machine
        // is shared, so one wall-clock reading measures the load as much as
        // the code.
        let mut best = vec![KILL_AFTER; counts.len()];
        for _ in 0..3 {
            for (index, &count) in counts.iter().enumerate() {
                let _timed = timed();
                best[index] = best[index].min(batch(&input, &locators, count));
            }
        }

        let mut previous: Option<(usize, Duration)> = None;
        for (&count, &elapsed) in counts.iter().zip(&best) {
            println!(
                "{count} batched cell edits: {elapsed:?} ({:.3} us/edit)",
                elapsed.as_secs_f64() * 1e6 / count as f64
            );
            if let Some((small_count, small)) = previous {
                let growth = elapsed.as_secs_f64() / small.as_secs_f64();
                println!("{small_count} -> {count} edits: {growth:.2}x time");
                assert!(
                    growth < 2.5,
                    "doubling the edit count from {small_count} to {count} multiplied the time \
                     by {growth:.2}x ({small:?} -> {elapsed:?}); the batch is re-crossing the \
                     archive per edit"
                );
            }
            previous = Some((count, elapsed));
        }
    }

    #[test]
    fn a_batch_costs_far_less_than_single_edit_round_trips() {
        let input = workbook(200, 20);
        let locators = cell_locators(&input);
        let count = 200;

        let _timed = timed();
        let batched = batch(&input, &locators, count);

        let started = Instant::now();
        let mut current = input.clone();
        for (index, opaque) in locators.iter().take(count).enumerate() {
            let target = decode_locator(opaque).expect("the token round-trips");
            current = spreadsheet::xlsx_edit_cell(
                &current,
                &target,
                spreadsheet::XlsxCellEdit::SetValue(spreadsheet::XlsxValue::String(format!(
                    "edited {index}"
                ))),
            )
            .expect("the single edit applies")
            .0;
        }
        let one_at_a_time = started.elapsed();

        println!(
            "{count} edits: batched {batched:?}, one call at a time {one_at_a_time:?} ({:.1}x)",
            one_at_a_time.as_secs_f64() / batched.as_secs_f64()
        );
        assert!(
            batched * 10 < one_at_a_time,
            "a batch of {count} edits took {batched:?} against {one_at_a_time:?} one call at a \
             time; the batch is not saving archive passes"
        );
    }

    #[test]
    fn many_cell_edits_apply_within_a_bounded_time() {
        // 20,000 cell edits over a 20,000-cell workbook.
        let budget = Duration::from_secs(9);
        // The gate is held here, not on the worker: waiting for another
        // test's run must never count against this one's hard stop.
        let _timed = timed();
        let (tx, rx) = mpsc::channel();
        std::thread::spawn(move || {
            let input = workbook(1_000, 20);
            let locators = cell_locators(&input);
            let count = locators.len();
            let _ = tx.send((count, batch(&input, &locators, count)));
        });
        let Ok((count, elapsed)) = rx.recv_timeout(KILL_AFTER) else {
            eprintln!("20,000 cell edits did not apply within {KILL_AFTER:?}; ending the run");
            std::process::exit(1);
        };
        println!("{count} cell edits: {elapsed:?}");
        assert!(
            elapsed < budget,
            "{count} cell edits took {elapsed:?}, over the {budget:?} budget"
        );
    }
}
