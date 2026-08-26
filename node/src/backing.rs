//! Additive native-evidence and lossless-writer boundary for Glinda.

use base64::{Engine as _, engine::general_purpose::URL_SAFE_NO_PAD};
use napi::bindgen_prelude::*;
use napi_derive::napi;
use serde::{Deserialize, Serialize};

use anydoc::model;

#[napi(object)]
pub struct DocxCreateBlock {
    /// paragraph, heading, table, or styledTable.
    pub kind: String,
    pub text: Option<String>,
    pub level: Option<u32>,
    pub rows: Option<Vec<Vec<String>>>,
    pub widths: Option<Vec<u32>>,
    pub header_fill: Option<String>,
}

#[napi(object)]
pub struct DocxCreateOptions {
    pub blocks: Vec<DocxCreateBlock>,
    pub title: String,
    pub author: String,
    pub created_at: String,
}

/// Create the DOCX family Glinda builds from scratch.
#[napi]
pub fn docx_create(blocks: Vec<DocxCreateBlock>) -> Result<Uint8Array> {
    docx_create_with_properties(DocxCreateOptions {
        blocks,
        title: String::new(),
        author: String::new(),
        created_at: String::new(),
    })
}

#[napi]
pub fn docx_create_with_properties(options: DocxCreateOptions) -> Result<Uint8Array> {
    let DocxCreateOptions { blocks, title, author, created_at } = options;
    let blocks = blocks
        .into_iter()
        .map(|block| match block.kind.as_str() {
            "paragraph" => Ok(anydoc::office_create::DocxCreateBlock::Paragraph(
                block.text.unwrap_or_default(),
            )),
            "listItem" => {
                Ok(anydoc::office_create::DocxCreateBlock::ListItem(block.text.unwrap_or_default()))
            }
            "heading" => Ok(anydoc::office_create::DocxCreateBlock::Heading {
                level: block.level.unwrap_or(1).clamp(1, 9) as u8,
                text: block.text.unwrap_or_default(),
            }),
            "table" => {
                Ok(anydoc::office_create::DocxCreateBlock::Table(block.rows.unwrap_or_default()))
            }
            "styledTable" => Ok(anydoc::office_create::DocxCreateBlock::StyledTable {
                rows: block.rows.unwrap_or_default(),
                widths: block.widths.unwrap_or_default(),
                header_fill: block.header_fill.unwrap_or_else(|| "D9EAF7".into()),
            }),
            kind => Err(Error::from_reason(format!("unsupported DOCX create block: {kind}"))),
        })
        .collect::<Result<Vec<_>>>()?;
    anydoc::office_create::docx_create_with_properties(&blocks, &title, &author, &created_at)
        .map(Uint8Array::from)
        .map_err(|error| Error::from_reason(error.to_string()))
}

/// Create a DOCX whose paragraphs retain the page coordinates in Glinda's
/// positioned PDF text dump.
#[napi]
pub fn docx_create_positioned_dump(dump: String) -> Result<Uint8Array> {
    anydoc::office_create::docx_create_positioned_dump(&dump)
        .map(Uint8Array::from)
        .map_err(|error| Error::from_reason(error.to_string()))
}

#[napi(object)]
#[derive(Clone)]
pub struct SourceLocator {
    /// Versioned, complete mutation address. Consumers must store and return
    /// this value rather than rebuilding it from the display fields below.
    pub opaque: String,
    pub format: String,
    pub part: String,
    pub kind: String,
    pub native_id: Option<String>,
    pub native_name: Option<String>,
    pub path: Vec<u32>,
}

#[napi(object)]
pub struct SourceNode {
    pub locator: SourceLocator,
    pub text: Option<String>,
    pub metadata: Option<SourceMetadata>,
}

#[napi(object)]
pub struct PptxSlideProductionMetrics {
    pub slide_number: u32,
    pub locator: SourceLocator,
    pub hidden: bool,
    pub word_count: u32,
    pub notes_word_count: u32,
    pub text_box_count: u32,
    pub table_count: u32,
    pub chart_count: u32,
    pub image_count: u32,
    pub hyperlink_count: u32,
    pub video_count: u32,
    pub audio_count: u32,
    pub media_count: u32,
    pub transition_count: u32,
    pub animations_present: bool,
    pub small_font_run_count: u32,
    pub dense: bool,
}

#[napi(object)]
pub struct PptxProductionMetrics {
    pub file_name: String,
    pub total_slides: u32,
    pub hidden_slides: u32,
    pub slide_word_count: u32,
    pub notes_word_count: u32,
    pub total_word_count: u32,
    pub text_box_count: u32,
    pub table_count: u32,
    pub chart_count: u32,
    pub image_count: u32,
    pub unique_fonts: Vec<String>,
    pub non_theme_fonts: Vec<String>,
    pub animations_present: bool,
    pub hyperlink_count: u32,
    pub interactive_present: bool,
    pub video_count: u32,
    pub audio_count: u32,
    pub media_count: u32,
    pub transition_count: u32,
    pub slide_width_emu: f64,
    pub slide_height_emu: f64,
    pub aspect_ratio: f64,
    pub small_font_run_count: u32,
    pub dense_slide_count: u32,
    pub slides: Vec<PptxSlideProductionMetrics>,
}

#[napi(object)]
pub struct PptxThemeColor {
    pub name: String,
    pub value: String,
}

#[napi(object)]
pub struct PptxSlideDesign {
    pub slide_number: u32,
    pub locator: SourceLocator,
    pub background: Option<String>,
    pub fonts: Vec<String>,
}

#[napi(object)]
pub struct PptxDesignFacts {
    pub theme_colors: Vec<PptxThemeColor>,
    pub fonts: Vec<String>,
    pub slides: Vec<PptxSlideDesign>,
}

#[napi(object)]
pub struct DocxPackageInspect {
    pub paragraphs: u32,
    pub hyperlinks: u32,
    pub tracked_changes: u32,
    pub comments: u32,
    pub hidden_runs: u32,
}

#[napi(object)]
pub struct PptxSlideSnapshot {
    pub slide_number: u32,
    pub locator: SourceLocator,
    pub text: String,
    pub notes: String,
    pub shape_count: u32,
    pub text_box_count: u32,
    pub table_count: u32,
    pub chart_count: u32,
    pub image_count: u32,
    pub hyperlink_count: u32,
    pub video_count: u32,
    pub audio_count: u32,
    pub media_count: u32,
    pub text_blocks: Vec<String>,
    pub hyperlink_targets: Vec<String>,
    pub image_fingerprints: Vec<String>,
    pub chart_fingerprints: Vec<String>,
    pub table_fingerprints: Vec<String>,
}

#[napi(object)]
pub struct PptxSlideChange {
    pub kind: String,
    pub label: String,
    pub original: String,
    pub revised: String,
}

#[napi(object)]
pub struct PptxSlideDiff {
    pub slide_number: u32,
    pub status: String,
    pub changes: Vec<PptxSlideChange>,
    pub original: Option<PptxSlideSnapshot>,
    pub revised: Option<PptxSlideSnapshot>,
}

#[napi(object)]
pub struct PptxComparison {
    pub original_file_name: String,
    pub revised_file_name: String,
    pub original_slide_count: u32,
    pub revised_slide_count: u32,
    pub compared_slide_count: u32,
    pub added_slides: u32,
    pub removed_slides: u32,
    pub changed_slides: u32,
    pub change_count: u32,
    pub slides: Vec<PptxSlideDiff>,
}

#[napi(object)]
pub struct PptxChartText {
    pub locator: SourceLocator,
    pub kind: String,
    pub value: String,
}

/// Stable, versioned evidence object. Fields which do not apply to `kind` are
/// absent. This deliberately mirrors the Rust evidence model without exposing
/// Rust's Debug format as an API.
#[napi(object)]
#[derive(Default)]
pub struct SourceMetadata {
    pub schema_version: u32,
    pub kind: String,
    pub native_nodes: Option<Vec<NativeXmlNode>>,
    pub relationship_id: Option<String>,
    pub media_part: Option<String>,
    pub embedded: Option<bool>,
    pub format: Option<String>,
    pub capabilities: Option<Vec<String>>,
    pub order: Option<u32>,
    pub name: Option<String>,
    pub visibility: Option<String>,
    pub protected: Option<bool>,
    pub data_validation_count: Option<u32>,
    pub address: Option<String>,
    pub raw_value: Option<String>,
    pub displayed_value: Option<String>,
    pub value_type: Option<String>,
    pub formula: Option<String>,
    pub cached_value: Option<String>,
    pub style_index: Option<u32>,
    pub style: Option<SpreadsheetCellStyle>,
    pub row: Option<u32>,
    pub height: Option<f64>,
    pub hidden: Option<bool>,
    pub outline_level: Option<u32>,
    pub min: Option<u32>,
    pub max: Option<u32>,
    pub width: Option<f64>,
    pub local_sheet_id: Option<u32>,
    pub display_name: Option<String>,
    pub reference: Option<String>,
    pub subject: Option<String>,
    pub relationship_type: Option<String>,
    pub shape_kind: Option<String>,
    pub transform: Option<PptxTransform>,
    pub slide_transform: Option<PptxTransform>,
    pub fill_nodes: Option<Vec<NativeXmlNode>>,
    pub preset_geometry: Option<String>,
    pub paragraph_style: Option<String>,
    pub list_level: Option<u32>,
    pub placeholder_type: Option<String>,
    pub placeholder_index: Option<String>,
    pub chart_type: Option<String>,
    pub category_count: Option<u32>,
    pub series_count: Option<u32>,
}

#[napi(object)]
pub struct PptxTransform {
    pub x: i64,
    pub y: i64,
    pub cx: i64,
    pub cy: i64,
}

/// One entry in a lossless pre-order representation of a native XML tree.
/// `depth` reconstructs parentage and array order preserves mixed content.
#[napi(object)]
pub struct NativeXmlNode {
    pub kind: String,
    pub depth: u32,
    pub namespace: Option<String>,
    pub name: Option<String>,
    pub attributes: Vec<NativeXmlAttribute>,
    pub text: Option<String>,
}

#[napi(object)]
pub struct NativeXmlAttribute {
    pub namespace: Option<String>,
    pub name: String,
    pub value: String,
}

#[napi(object)]
pub struct SpreadsheetCellStyle {
    pub number_format: String,
    pub font_name: String,
    pub font_size: Option<f64>,
    pub bold: bool,
    pub italic: bool,
    pub fill: String,
    pub border: String,
    pub horizontal_alignment: String,
    pub vertical_alignment: String,
    pub wrap_text: bool,
    pub locked: Option<bool>,
    pub hidden: Option<bool>,
}

#[napi(object)]
pub struct SourceLoss {
    pub owner: Option<SourceLocator>,
    pub kind: String,
    pub feature: String,
}

#[napi(object)]
pub struct DocumentWithSource {
    pub document: crate::Document,
    pub nodes: Vec<SourceNode>,
    pub projections: Vec<TextProjection>,
    pub losses: Vec<SourceLoss>,
}

#[napi(object)]
pub struct TextProjection {
    pub paragraph: SourceLocator,
    pub role: String,
    pub start: u32,
    pub end: u32,
    pub origin: ProjectionOrigin,
}

#[napi(object)]
pub struct ProjectionOrigin {
    /// direct, synthetic, or composite.
    pub kind: String,
    pub source: Option<SourceLocator>,
    pub sources: Option<Vec<SourceLocator>>,
    pub synthetic_kind: Option<String>,
}

#[napi(object)]
pub struct PreservationEntry {
    pub part: String,
    pub byte_identical: bool,
    pub reason: String,
}

#[napi(object)]
pub struct WriteResult {
    pub bytes: Uint8Array,
    pub preservation: Vec<PreservationEntry>,
}

#[napi(object)]
pub struct OptionalTextRow {
    pub cells: Vec<Option<String>>,
}

#[napi(object)]
pub struct ParagraphValue {
    pub para_id: String,
    pub text: String,
}

/// One edit in an ordered transaction. `operation` selects the fields used.
/// Locators must be copied unchanged from source evidence.
#[napi(object)]
#[derive(Default)]
pub struct BatchEdit {
    pub operation: String,
    pub locator: Option<SourceLocator>,
    pub locators: Option<Vec<SourceLocator>>,
    pub text: Option<String>,
    pub original: Option<String>,
    pub author: Option<String>,
    pub date: Option<String>,
    pub lines: Option<Vec<String>>,
    pub level: Option<u32>,
    pub hidden: Option<bool>,
    pub replacement: Option<Uint8Array>,
    pub latin: Option<String>,
    pub east_asian: Option<String>,
    pub percent: Option<f64>,
    pub para_id: Option<String>,
    pub new_slide_id: Option<String>,
    pub new_slide_number: Option<u32>,
    pub number: Option<f64>,
    pub boolean: Option<bool>,
    pub cells: Option<Vec<Option<String>>>,
    pub member_rows: Option<Vec<u32>>,
    pub rows: Option<Vec<OptionalTextRow>>,
    pub values: Option<Vec<ParagraphValue>>,
    pub items: Option<Vec<ImageCaptionItem>>,
    pub end_texts: Option<Vec<String>>,
    pub heading_style: Option<String>,
    pub para_ids: Option<Vec<String>>,
    pub address: Option<String>,
    pub reference: Option<String>,
    pub categories: Option<Vec<String>>,
    pub series: Option<Vec<PptxChartSeriesFill>>,
}

#[napi(object)]
pub struct PptxChartSeriesFill {
    pub name: String,
    pub values: Vec<f64>,
}

#[napi(object)]
pub struct ImageCaptionItem {
    pub image: Uint8Array,
    pub caption: String,
}

#[napi(object)]
pub struct XlsxBuildCell {
    pub text: Option<String>,
    pub number: Option<f64>,
    pub boolean: Option<bool>,
    pub formula: Option<String>,
    pub style_index: Option<u32>,
}

#[napi(object)]
pub struct XlsxBuildRow {
    pub cells: Vec<XlsxBuildCell>,
}

#[napi(object)]
pub struct XlsxBuildStyle {
    pub bold: Option<bool>,
    pub font_color: Option<String>,
    pub fill_color: Option<String>,
    pub wrap_text: Option<bool>,
    pub horizontal_alignment: Option<String>,
    pub vertical_alignment: Option<String>,
    pub number_format: Option<String>,
}

#[napi(object)]
pub struct XlsxBuildSheet {
    pub name: String,
    pub rows: Vec<XlsxBuildRow>,
    pub column_widths: Option<Vec<f64>>,
    pub row_heights: Option<Vec<f64>>,
    pub auto_filter: Option<String>,
    pub visibility: Option<String>,
    pub protected: Option<bool>,
    pub frozen_rows: Option<u32>,
    pub validations: Option<Vec<XlsxBuildValidation>>,
}

#[napi(object)]
pub struct XlsxBuildValidation {
    pub sqref: String,
    pub formula: String,
}

#[napi(object)]
pub struct XlsxBuildWorkbook {
    pub sheets: Vec<XlsxBuildSheet>,
    pub styles: Option<Vec<XlsxBuildStyle>>,
}

#[napi(object)]
pub struct XlsxImagePlacement {
    pub row_index: u32,
    pub column_index: u32,
    pub bytes: Uint8Array,
    pub extension: String,
}

#[napi(object)]
pub struct XlsxBatchCellEdit {
    pub sheet: SourceLocator,
    pub address: String,
    pub text: Option<String>,
    pub formula: Option<String>,
    pub clear: Option<bool>,
    pub fill_color: Option<String>,
    pub wrap_text: Option<bool>,
}

#[napi(object)]
pub struct XlsxBatchColumnWidth {
    pub sheet: SourceLocator,
    pub column: u32,
    pub width: f64,
}

#[napi(object)]
pub struct XlsxRichTextRun {
    pub text: String,
    pub font_color: Option<String>,
}

#[napi(object)]
pub struct XlsxPackageEvidence {
    pub parts: Vec<String>,
    pub drawings: Vec<String>,
    pub vml_drawings: Vec<String>,
    pub control_properties: Vec<String>,
    pub table_refs: Vec<String>,
}

#[napi(object)]
pub struct XlsxSheetConstraints {
    pub sheet_name: String,
    pub protected: bool,
    pub data_validation_count: u32,
    pub hidden_state: String,
}

#[napi(object)]
pub struct XlsxWorkbookConstraints {
    pub sheets: Vec<XlsxSheetConstraints>,
}

#[napi(object)]
pub struct XlsxPackageComparison {
    pub passed: bool,
    pub compared_part_count: u32,
    pub mismatched_parts: Vec<String>,
    pub missing_parts: Vec<String>,
    pub extra_parts: Vec<String>,
}

fn build_visibility(value: Option<String>) -> Result<model::SpreadsheetSheetVisibility> {
    match value.as_deref().unwrap_or("visible") {
        "visible" => Ok(model::SpreadsheetSheetVisibility::Visible),
        "hidden" => Ok(model::SpreadsheetSheetVisibility::Hidden),
        "veryHidden" => Ok(model::SpreadsheetSheetVisibility::VeryHidden),
        other => Err(Error::from_reason(format!("unknown XLSX sheet visibility: {other}"))),
    }
}

fn build_cell(cell: XlsxBuildCell) -> Result<anydoc::spreadsheet::XlsxBuildCell> {
    let mut values = Vec::new();
    if let Some(value) = cell.text {
        values.push(anydoc::spreadsheet::XlsxValue::String(value));
    }
    if let Some(value) = cell.number {
        values.push(anydoc::spreadsheet::XlsxValue::Number(value));
    }
    if let Some(value) = cell.boolean {
        values.push(anydoc::spreadsheet::XlsxValue::Boolean(value));
    }
    if values.len() > 1 {
        return Err(Error::from_reason("generated XLSX cell accepts one scalar value"));
    }
    Ok(anydoc::spreadsheet::XlsxBuildCell {
        value: values.pop(),
        formula: cell.formula,
        style: cell.style_index,
    })
}

#[napi]
pub fn xlsx_build(spec: XlsxBuildWorkbook) -> Result<Uint8Array> {
    let styles = spec
        .styles
        .unwrap_or_default()
        .into_iter()
        .map(|style| anydoc::spreadsheet::XlsxBuildStyle {
            bold: style.bold.unwrap_or(false),
            font_color: style.font_color,
            fill_color: style.fill_color,
            wrap_text: style.wrap_text.unwrap_or(false),
            horizontal_alignment: style.horizontal_alignment,
            vertical_alignment: style.vertical_alignment,
            number_format: style.number_format,
        })
        .collect();
    let sheets = spec
        .sheets
        .into_iter()
        .map(|sheet| {
            Ok(anydoc::spreadsheet::XlsxBuildSheet {
                name: sheet.name,
                rows: sheet
                    .rows
                    .into_iter()
                    .map(|row| row.cells.into_iter().map(build_cell).collect())
                    .collect::<Result<_>>()?,
                column_widths: sheet.column_widths.unwrap_or_default(),
                row_heights: sheet.row_heights.unwrap_or_default(),
                auto_filter: sheet.auto_filter,
                visibility: build_visibility(sheet.visibility)?,
                protected: sheet.protected.unwrap_or(false),
                frozen_rows: sheet.frozen_rows.unwrap_or(0),
                validations: sheet
                    .validations
                    .unwrap_or_default()
                    .into_iter()
                    .map(|rule| anydoc::spreadsheet::XlsxBuildValidation {
                        sqref: rule.sqref,
                        formula: rule.formula,
                    })
                    .collect(),
            })
        })
        .collect::<Result<_>>()?;
    anydoc::spreadsheet::xlsx_build(&anydoc::spreadsheet::XlsxBuildWorkbook { sheets, styles })
        .map(Into::into)
        .map_err(native_error)
}

#[napi]
pub fn xlsx_set_sheet_images(
    bytes: Uint8Array,
    sheet: SourceLocator,
    placements: Vec<XlsxImagePlacement>,
) -> Result<WriteResult> {
    let placements = placements
        .into_iter()
        .map(|placement| anydoc::spreadsheet::XlsxImagePlacement {
            row_index: placement.row_index,
            column_index: placement.column_index,
            bytes: placement.bytes.to_vec(),
            extension: placement.extension,
        })
        .collect::<Vec<_>>();
    anydoc::spreadsheet::xlsx_set_sheet_images(&bytes, &sheet.try_into()?, &placements)
        .map(written)
        .map_err(native_error)
}

#[napi]
pub fn xlsx_package_evidence(bytes: Uint8Array) -> Result<XlsxPackageEvidence> {
    anydoc::spreadsheet::xlsx_package_evidence(&bytes)
        .map(|value| XlsxPackageEvidence {
            parts: value.parts,
            drawings: value.drawings,
            vml_drawings: value.vml_drawings,
            control_properties: value.control_properties,
            table_refs: value.table_refs,
        })
        .map_err(native_error)
}

#[napi]
pub fn xlsx_inspect_workbook_constraints(bytes: Uint8Array) -> Result<XlsxWorkbookConstraints> {
    anydoc::spreadsheet::xlsx_inspect_workbook_constraints(&bytes)
        .map(|value| XlsxWorkbookConstraints {
            sheets: value
                .sheets
                .into_iter()
                .map(|sheet| XlsxSheetConstraints {
                    sheet_name: sheet.name,
                    protected: sheet.protected,
                    data_validation_count: sheet.data_validation_count,
                    hidden_state: visibility(sheet.visibility),
                })
                .collect(),
        })
        .map_err(native_error)
}

#[napi]
pub fn xlsx_compare_packages(
    source: Uint8Array,
    output: Uint8Array,
    mutable_parts: Vec<String>,
) -> Result<XlsxPackageComparison> {
    anydoc::spreadsheet::xlsx_compare_packages(&source, &output, &mutable_parts)
        .map(|value| XlsxPackageComparison {
            passed: value.passed,
            compared_part_count: value.compared_part_count,
            mismatched_parts: value.mismatched_parts,
            missing_parts: value.missing_parts,
            extra_parts: value.extra_parts,
        })
        .map_err(native_error)
}

#[napi]
pub fn xlsx_compare_cell_edit_packages(
    source: Uint8Array,
    output: Uint8Array,
) -> Result<XlsxPackageComparison> {
    anydoc::spreadsheet::xlsx_compare_cell_edit_packages(&source, &output)
        .map(|value| XlsxPackageComparison {
            passed: value.passed,
            compared_part_count: value.compared_part_count,
            mismatched_parts: value.mismatched_parts,
            missing_parts: value.missing_parts,
            extra_parts: value.extra_parts,
        })
        .map_err(native_error)
}

fn kind_name(kind: model::SourceNodeKind) -> &'static str {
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
        _ => "unknown",
    }
}

/// Normalized text stream name, spelled exactly as the previous
/// `format!("{:?}", role).to_ascii_lowercase()` spelled it.
fn role_name(role: model::NormalizedTextRole) -> &'static str {
    match role {
        model::NormalizedTextRole::Content => "content",
        model::NormalizedTextRole::ListLabel => "listlabel",
        _ => "unknown",
    }
}

/// Synthetic-text reason name, spelled exactly as the previous
/// `format!("{kind:?}").to_ascii_lowercase()` spelled it.
fn synthetic_kind_name(kind: model::SyntheticTextKind) -> &'static str {
    match kind {
        model::SyntheticTextKind::ListLabel => "listlabel",
        model::SyntheticTextKind::HeadingNumber => "headingnumber",
        _ => "unknown",
    }
}

/// Loss class name, spelled exactly as the previous
/// `format!("{:?}", loss.kind).to_ascii_lowercase()` spelled it.
fn loss_kind_name(kind: model::SourceLossKind) -> &'static str {
    match kind {
        model::SourceLossKind::Flattened => "flattened",
        model::SourceLossKind::Skipped => "skipped",
        model::SourceLossKind::Partial => "partial",
        _ => "unknown",
    }
}

fn parse_kind(kind: &str) -> Result<model::SourceNodeKind> {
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
        _ => return Err(Error::from_reason(format!("unknown source locator kind: {kind}"))),
    })
}

impl From<model::SourceLocator> for SourceLocator {
    fn from(value: model::SourceLocator) -> Self {
        let opaque = encode_locator(&value);
        Self {
            opaque,
            format: value.format,
            part: value.part,
            kind: kind_name(value.kind).into(),
            native_id: value.native_id,
            native_name: value.native_name,
            path: value.path,
        }
    }
}

impl TryFrom<SourceLocator> for model::SourceLocator {
    type Error = Error;
    fn try_from(value: SourceLocator) -> Result<Self> {
        decode_locator(&value.opaque)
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

fn encode_locator(value: &model::SourceLocator) -> String {
    let token = LocatorTokenRef {
        v: 1,
        format: &value.format,
        part: &value.part,
        kind: kind_name(value.kind),
        native_id: value.native_id.as_deref(),
        native_name: value.native_name.as_deref(),
        path: &value.path,
    };
    URL_SAFE_NO_PAD.encode(serde_json::to_vec(&token).expect("locator token is serializable"))
}

fn decode_locator(opaque: &str) -> Result<model::SourceLocator> {
    let bytes = URL_SAFE_NO_PAD
        .decode(opaque)
        .map_err(|_| Error::from_reason("invalid source locator token"))?;
    let token: LocatorToken = serde_json::from_slice(&bytes)
        .map_err(|_| Error::from_reason("invalid source locator token"))?;
    if token.v != 1 {
        return Err(Error::from_reason(format!("unsupported source locator version: {}", token.v)));
    }
    Ok(model::SourceLocator {
        format: token.format,
        part: token.part,
        kind: parse_kind(&token.kind)?,
        native_id: token.native_id,
        native_name: token.native_name,
        path: token.path,
    })
}

fn pptx_slide_metrics(
    value: anydoc::presentation_analysis::PptxSlideProductionMetrics,
) -> PptxSlideProductionMetrics {
    PptxSlideProductionMetrics {
        slide_number: value.slide_number,
        locator: value.locator.into(),
        hidden: value.hidden,
        word_count: value.word_count,
        notes_word_count: value.notes_word_count,
        text_box_count: value.text_box_count,
        table_count: value.table_count,
        chart_count: value.chart_count,
        image_count: value.image_count,
        hyperlink_count: value.hyperlink_count,
        video_count: value.video_count,
        audio_count: value.audio_count,
        media_count: value.media_count,
        transition_count: value.transition_count,
        animations_present: value.animations_present,
        small_font_run_count: value.small_font_run_count,
        dense: value.dense,
    }
}

fn pptx_snapshot(value: anydoc::presentation_analysis::PptxSlideSnapshot) -> PptxSlideSnapshot {
    PptxSlideSnapshot {
        slide_number: value.slide_number,
        locator: value.locator.into(),
        text: value.text,
        notes: value.notes,
        shape_count: value.shape_count,
        text_box_count: value.text_box_count,
        table_count: value.table_count,
        chart_count: value.chart_count,
        image_count: value.image_count,
        hyperlink_count: value.hyperlink_count,
        video_count: value.video_count,
        audio_count: value.audio_count,
        media_count: value.media_count,
        text_blocks: value.text_blocks,
        hyperlink_targets: value.hyperlink_targets,
        image_fingerprints: value.image_fingerprints,
        chart_fingerprints: value.chart_fingerprints,
        table_fingerprints: value.table_fingerprints,
    }
}

/// Compute the typed PowerPoint production measurements Glinda consumes.
#[napi]
pub fn pptx_production_metrics(
    bytes: Uint8Array,
    file_name: String,
) -> Result<PptxProductionMetrics> {
    let value = anydoc::presentation_analysis::pptx_production_metrics(&bytes, &file_name)
        .map_err(native_error)?;
    Ok(PptxProductionMetrics {
        file_name: value.file_name,
        total_slides: value.total_slides,
        hidden_slides: value.hidden_slides,
        slide_word_count: value.slide_word_count,
        notes_word_count: value.notes_word_count,
        total_word_count: value.total_word_count,
        text_box_count: value.text_box_count,
        table_count: value.table_count,
        chart_count: value.chart_count,
        image_count: value.image_count,
        unique_fonts: value.unique_fonts,
        non_theme_fonts: value.non_theme_fonts,
        animations_present: value.animations_present,
        hyperlink_count: value.hyperlink_count,
        interactive_present: value.interactive_present,
        video_count: value.video_count,
        audio_count: value.audio_count,
        media_count: value.media_count,
        transition_count: value.transition_count,
        slide_width_emu: value.slide_width_emu as f64,
        slide_height_emu: value.slide_height_emu as f64,
        aspect_ratio: value.aspect_ratio,
        small_font_run_count: value.small_font_run_count,
        dense_slide_count: value.dense_slide_count,
        slides: value.slides.into_iter().map(pptx_slide_metrics).collect(),
    })
}

/// Inspect theme colours, slide backgrounds and fonts as typed facts.
#[napi]
pub fn pptx_inspect_design(bytes: Uint8Array) -> Result<PptxDesignFacts> {
    let value = anydoc::presentation_analysis::pptx_inspect_design(&bytes).map_err(native_error)?;
    Ok(PptxDesignFacts {
        theme_colors: value
            .theme_colors
            .into_iter()
            .map(|color| PptxThemeColor { name: color.name, value: color.value })
            .collect(),
        fonts: value.fonts,
        slides: value
            .slides
            .into_iter()
            .map(|slide| PptxSlideDesign {
                slide_number: slide.slide_number,
                locator: slide.locator.into(),
                background: slide.background,
                fonts: slide.fonts,
            })
            .collect(),
    })
}

/// Count DOCX paragraphs, hyperlinks, tracked changes, comments and hidden runs.
#[napi]
pub fn docx_inspect_package(bytes: Uint8Array) -> Result<DocxPackageInspect> {
    let value = anydoc::office_read::docx_inspect_package(&bytes).map_err(native_error)?;
    Ok(DocxPackageInspect {
        paragraphs: value.paragraphs,
        hyperlinks: value.hyperlinks,
        tracked_changes: value.tracked_changes,
        comments: value.comments,
        hidden_runs: value.hidden_runs,
    })
}

/// Compare 2 PowerPoint byte streams and return typed slide-level evidence.
#[napi]
pub fn pptx_compare(
    original: Uint8Array,
    revised: Uint8Array,
    original_file_name: String,
    revised_file_name: String,
) -> Result<PptxComparison> {
    let value = anydoc::presentation_analysis::pptx_compare(
        &original,
        &revised,
        &original_file_name,
        &revised_file_name,
    )
    .map_err(native_error)?;
    Ok(PptxComparison {
        original_file_name: value.original_file_name,
        revised_file_name: value.revised_file_name,
        original_slide_count: value.original_slide_count,
        revised_slide_count: value.revised_slide_count,
        compared_slide_count: value.compared_slide_count,
        added_slides: value.added_slides,
        removed_slides: value.removed_slides,
        changed_slides: value.changed_slides,
        change_count: value.change_count,
        slides: value
            .slides
            .into_iter()
            .map(|slide| PptxSlideDiff {
                slide_number: slide.slide_number,
                status: match slide.status {
                    anydoc::presentation_analysis::PptxSlideStatus::Unchanged => "unchanged",
                    anydoc::presentation_analysis::PptxSlideStatus::Changed => "changed",
                    anydoc::presentation_analysis::PptxSlideStatus::Added => "added",
                    anydoc::presentation_analysis::PptxSlideStatus::Removed => "removed",
                }
                .into(),
                changes: slide
                    .changes
                    .into_iter()
                    .map(|change| PptxSlideChange {
                        kind: change.kind,
                        label: change.label,
                        original: change.original,
                        revised: change.revised,
                    })
                    .collect(),
                original: slide.original.map(pptx_snapshot),
                revised: slide.revised.map(pptx_snapshot),
            })
            .collect(),
    })
}

fn push_native_node(node: &model::NativeNode, depth: u32, out: &mut Vec<NativeXmlNode>) {
    match node {
        model::NativeNode::Text(text) => out.push(NativeXmlNode {
            kind: "text".into(),
            depth,
            namespace: None,
            name: None,
            attributes: Vec::new(),
            text: Some(text.clone()),
        }),
        model::NativeNode::Element(element) => push_native_element(element, depth, out),
    }
}

fn push_native_element(element: &model::NativeElement, depth: u32, out: &mut Vec<NativeXmlNode>) {
    out.push(NativeXmlNode {
        kind: "element".into(),
        depth,
        namespace: element.namespace.clone(),
        name: Some(element.name.clone()),
        attributes: element
            .attributes
            .iter()
            .map(|attribute| NativeXmlAttribute {
                namespace: attribute.namespace.clone(),
                name: attribute.name.clone(),
                value: attribute.value.clone(),
            })
            .collect(),
        text: None,
    });
    for child in &element.children {
        push_native_node(child, depth + 1, out);
    }
}

fn native_nodes(element: &model::NativeElement) -> Vec<NativeXmlNode> {
    let mut out = Vec::new();
    push_native_element(element, 0, &mut out);
    out
}

fn visibility(value: model::SpreadsheetSheetVisibility) -> String {
    match value {
        model::SpreadsheetSheetVisibility::Visible => "visible",
        model::SpreadsheetSheetVisibility::Hidden => "hidden",
        model::SpreadsheetSheetVisibility::VeryHidden => "veryHidden",
        model::SpreadsheetSheetVisibility::Unknown => "unknown",
        _ => "unknown",
    }
    .into()
}

fn value_type(value: model::SpreadsheetValueType) -> String {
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
        _ => "unknown",
    }
    .into()
}

fn cell_style(style: model::SpreadsheetCellStyle) -> SpreadsheetCellStyle {
    SpreadsheetCellStyle {
        number_format: style.number_format,
        font_name: style.font_name,
        font_size: style.font_size,
        bold: style.bold,
        italic: style.italic,
        fill: style.fill,
        border: style.border,
        horizontal_alignment: style.horizontal_alignment,
        vertical_alignment: style.vertical_alignment,
        wrap_text: style.wrap_text,
        locked: style.locked,
        hidden: style.hidden,
    }
}

fn metadata(value: model::SourceMetadata) -> SourceMetadata {
    use model::SourceMetadata as M;
    let mut out = SourceMetadata { schema_version: 1, ..Default::default() };
    match value {
        M::DocxNative { element } => {
            out.kind = "docxNative".into();
            out.native_nodes = Some(native_nodes(&element));
        }
        M::DocxImage { relationship_id, media_part } => {
            out.kind = "docxImage".into();
            out.relationship_id = Some(relationship_id);
            out.media_part = media_part;
        }
        M::DocxParagraph { properties } => {
            out.kind = "docxParagraph".into();
            if let Some(properties) = properties.as_ref() {
                out.paragraph_style = native_descendant_attribute(properties, "pStyle", "val");
                out.list_level = native_descendant_attribute(properties, "ilvl", "val")
                    .and_then(|v| v.parse().ok());
            }
            out.native_nodes = properties.as_ref().map(native_nodes);
        }
        M::DocxRun { properties } => {
            out.kind = "docxRun".into();
            out.native_nodes = properties.as_ref().map(native_nodes);
        }
        M::PptxParagraph { properties } => {
            out.kind = "pptxParagraph".into();
            out.native_nodes = properties.as_ref().map(native_nodes);
        }
        M::PptxRun { properties } => {
            out.kind = "pptxRun".into();
            out.native_nodes = properties.as_ref().map(native_nodes);
        }
        M::PptxShape(shape) => {
            out.kind = "pptxShape".into();
            out.shape_kind = Some(shape.kind);
            out.transform =
                shape.transform.map(|v| PptxTransform { x: v.x, y: v.y, cx: v.cx, cy: v.cy });
            out.slide_transform =
                shape.slide_transform.map(|v| PptxTransform { x: v.x, y: v.y, cx: v.cx, cy: v.cy });
            out.fill_nodes = shape.fill.as_ref().map(native_nodes);
            out.preset_geometry = shape.preset_geometry;
            out.placeholder_type = shape.placeholder_type;
            out.placeholder_index = shape.placeholder_index;
        }
        M::PptxImage { relationship_id, embedded, media_part } => {
            out.kind = "pptxImage".into();
            out.relationship_id = Some(relationship_id);
            out.embedded = Some(embedded);
            out.media_part = media_part;
        }
        M::PptxChart { chart_type, category_count, series_count } => {
            out.kind = "pptxChart".into();
            out.chart_type = Some(chart_type);
            out.category_count = Some(category_count);
            out.series_count = Some(series_count);
        }
        M::Workbook { format, capabilities } => {
            out.kind = "workbook".into();
            out.format = Some(format);
            out.capabilities = Some(capabilities);
        }
        M::Sheet { order, name, visibility: v, protected, data_validation_count } => {
            out.kind = "sheet".into();
            out.order = Some(order);
            out.name = Some(name);
            out.visibility = Some(visibility(v));
            out.protected = Some(protected);
            out.data_validation_count = Some(data_validation_count);
        }
        M::Cell(cell) => {
            out.kind = "cell".into();
            out.address = Some(cell.address);
            out.raw_value = Some(cell.raw_value);
            out.displayed_value = Some(cell.displayed_value);
            out.value_type = Some(value_type(cell.value_type));
            out.formula = cell.formula;
            out.cached_value = cell.cached_value;
            out.style_index = cell.style_index;
            out.style = cell.style.map(cell_style);
        }
        M::SpreadsheetRow(row) => {
            out.kind = "spreadsheetRow".into();
            out.row = Some(row.row);
            out.height = row.height;
            out.hidden = Some(row.hidden);
            out.outline_level = Some(row.outline_level);
        }
        M::SpreadsheetColumn(column) => {
            out.kind = "spreadsheetColumn".into();
            out.min = Some(column.min);
            out.max = Some(column.max);
            out.width = column.width;
            out.hidden = Some(column.hidden);
            out.outline_level = Some(column.outline_level);
        }
        M::SpreadsheetDefinedName { name, formula, local_sheet_id } => {
            out.kind = "spreadsheetDefinedName".into();
            out.name = Some(name);
            out.formula = Some(formula);
            out.local_sheet_id = local_sheet_id;
        }
        M::SpreadsheetTable { name, display_name, reference } => {
            out.kind = "spreadsheetTable".into();
            out.name = Some(name);
            out.display_name = Some(display_name);
            out.reference = Some(reference);
        }
        M::SpreadsheetUnsupported { subject, relationship_type } => {
            out.kind = "spreadsheetUnsupported".into();
            out.subject = Some(subject);
            out.relationship_type = Some(relationship_type);
        }
        _ => {
            out.kind = "unknown".into();
        }
    }
    out
}

fn native_descendant_attribute(
    element: &model::NativeElement,
    element_name: &str,
    attribute_name: &str,
) -> Option<String> {
    if element.name == element_name
        && let Some(value) = element.attributes.iter().find(|v| v.name == attribute_name)
    {
        return Some(value.value.clone());
    }
    element.children.iter().find_map(|child| match child {
        model::NativeNode::Element(child) => {
            native_descendant_attribute(child, element_name, attribute_name)
        }
        model::NativeNode::Text(_) => None,
    })
}

fn ledger(value: anydoc::spreadsheet::PreservationLedger) -> Vec<PreservationEntry> {
    value
        .entries
        .into_iter()
        .map(|entry| PreservationEntry {
            part: entry.part,
            byte_identical: entry.byte_identical,
            reason: entry.reason,
        })
        .collect()
}

fn written(value: (Vec<u8>, anydoc::spreadsheet::PreservationLedger)) -> WriteResult {
    WriteResult { bytes: value.0.into(), preservation: ledger(value.1) }
}

fn native_error(error: anydoc::ConvertError) -> Error {
    Error::from_reason(format!("{}: {error}", error.code()))
}

/// Parse normalized content with its durable native locators and loss ledger.
#[napi]
pub fn to_document_with_source(
    bytes: Uint8Array,
    format: Option<crate::Format>,
) -> Result<DocumentWithSource> {
    let value =
        anydoc::to_document_with_source(&bytes, format.map(Into::into)).map_err(native_error)?;
    Ok(DocumentWithSource {
        document: value.document.into(),
        nodes: value
            .source
            .nodes
            .into_iter()
            .map(|node| SourceNode {
                locator: node.locator.into(),
                text: node.text,
                metadata: node.metadata.map(metadata),
            })
            .collect(),
        projections: value
            .source
            .projections
            .into_iter()
            .map(|projection| TextProjection {
                paragraph: projection.target.paragraph.into(),
                role: role_name(projection.target.role).into(),
                start: projection.target.start,
                end: projection.target.end,
                origin: match projection.origin {
                    model::ProjectionOrigin::Direct { source } => ProjectionOrigin {
                        kind: "direct".into(),
                        source: Some(source.into()),
                        sources: None,
                        synthetic_kind: None,
                    },
                    model::ProjectionOrigin::Synthetic { kind } => ProjectionOrigin {
                        kind: "synthetic".into(),
                        source: None,
                        sources: None,
                        synthetic_kind: Some(synthetic_kind_name(kind).into()),
                    },
                    model::ProjectionOrigin::Composite { sources } => ProjectionOrigin {
                        kind: "composite".into(),
                        source: None,
                        sources: Some(sources.into_iter().map(Into::into).collect()),
                        synthetic_kind: None,
                    },
                    _ => ProjectionOrigin {
                        kind: "unknown".into(),
                        source: None,
                        sources: None,
                        synthetic_kind: None,
                    },
                },
            })
            .collect(),
        losses: value
            .source
            .losses
            .into_iter()
            .map(|loss| SourceLoss {
                owner: loss.owner.map(Into::into),
                kind: loss_kind_name(loss.kind).into(),
                feature: loss.feature,
            })
            .collect(),
    })
}

#[napi]
pub fn docx_noop(bytes: Uint8Array) -> Result<Uint8Array> {
    anydoc::docx_no_op(&bytes).map(Into::into).map_err(native_error)
}

#[napi]
pub fn docx_replace_run_text(
    bytes: Uint8Array,
    locator: SourceLocator,
    text: String,
) -> Result<Uint8Array> {
    anydoc::docx_replace_run_text(&bytes, &locator.try_into()?, &text)
        .map(Into::into)
        .map_err(native_error)
}

#[napi]
pub fn docx_replace_paragraph_marked(
    bytes: Uint8Array,
    locator: SourceLocator,
    text: String,
) -> Result<Uint8Array> {
    anydoc::docx_replace_paragraph_marked(&bytes, &locator.try_into()?, &text)
        .map(Into::into)
        .map_err(native_error)
}

#[napi]
pub fn docx_track_paragraph_replacement(
    bytes: Uint8Array,
    locator: SourceLocator,
    original: String,
    replacement: String,
    author: String,
    date: String,
) -> Result<Uint8Array> {
    anydoc::docx_track_paragraph_replacement(
        &bytes,
        &locator.try_into()?,
        &original,
        &replacement,
        &author,
        &date,
    )
    .map(Into::into)
    .map_err(native_error)
}

#[napi]
pub fn docx_accept_all_tracked_changes(bytes: Uint8Array) -> Result<Uint8Array> {
    anydoc::docx_accept_all_tracked_changes(&bytes).map(Into::into).map_err(native_error)
}

#[napi]
pub fn docx_reject_all_tracked_changes(bytes: Uint8Array) -> Result<Uint8Array> {
    anydoc::docx_reject_all_tracked_changes(&bytes).map(Into::into).map_err(native_error)
}

#[napi]
pub fn docx_delete_paragraph(bytes: Uint8Array, locator: SourceLocator) -> Result<Uint8Array> {
    anydoc::docx_delete_paragraph(&bytes, &locator.try_into()?)
        .map(Into::into)
        .map_err(native_error)
}

#[napi]
pub fn docx_delete_section(
    bytes: Uint8Array,
    locator: SourceLocator,
    heading_style: String,
) -> Result<Uint8Array> {
    anydoc::docx_delete_section(&bytes, &locator.try_into()?, &heading_style)
        .map(Into::into)
        .map_err(native_error)
}

#[napi]
pub fn docx_delete_between(
    bytes: Uint8Array,
    locator: SourceLocator,
    end_texts: Vec<String>,
    boundary_heading_style: String,
) -> Result<Uint8Array> {
    anydoc::docx_delete_between(&bytes, &locator.try_into()?, &end_texts, &boundary_heading_style)
        .map(Into::into)
        .map_err(native_error)
}

#[napi]
pub fn docx_set_paragraph_level(
    bytes: Uint8Array,
    locator: SourceLocator,
    level: u32,
) -> Result<Uint8Array> {
    anydoc::docx_set_paragraph_level(&bytes, &locator.try_into()?, level)
        .map(Into::into)
        .map_err(native_error)
}

#[napi]
pub fn docx_insert_paragraph_after(
    bytes: Uint8Array,
    locator: SourceLocator,
    para_id: String,
    text: String,
) -> Result<Uint8Array> {
    anydoc::docx_insert_paragraph_after(&bytes, &locator.try_into()?, &para_id, &text)
        .map(Into::into)
        .map_err(native_error)
}

#[napi]
pub fn docx_replace_image(
    bytes: Uint8Array,
    locator: SourceLocator,
    replacement: Uint8Array,
) -> Result<Uint8Array> {
    anydoc::docx_replace_image(&bytes, &locator.try_into()?, &replacement)
        .map(Into::into)
        .map_err(native_error)
}

#[napi]
pub fn docx_fill_table_row_cells(
    bytes: Uint8Array,
    locator: SourceLocator,
    cells: Vec<Option<String>>,
) -> Result<Uint8Array> {
    anydoc::docx_fill_table_row_cells(&bytes, &locator.try_into()?, &cells)
        .map(Into::into)
        .map_err(native_error)
}

#[napi]
pub fn docx_expand_table_row_group(
    bytes: Uint8Array,
    locator: SourceLocator,
    member_rows: Vec<u32>,
    rows: Vec<OptionalTextRow>,
    para_ids: Vec<String>,
) -> Result<Uint8Array> {
    let rows: Vec<_> = rows.into_iter().map(|row| row.cells).collect();
    anydoc::docx_expand_table_row_group(
        &bytes,
        &locator.try_into()?,
        &member_rows,
        &rows,
        &para_ids,
    )
    .map(Into::into)
    .map_err(native_error)
}

#[napi]
pub fn docx_expand_paragraph_group(
    bytes: Uint8Array,
    members: Vec<SourceLocator>,
    values: Vec<ParagraphValue>,
) -> Result<Uint8Array> {
    let members: Result<Vec<_>> = members.into_iter().map(TryInto::try_into).collect();
    let values: Vec<_> = values.into_iter().map(|value| (value.para_id, value.text)).collect();
    anydoc::docx_expand_paragraph_group(&bytes, &members?, &values)
        .map(Into::into)
        .map_err(native_error)
}

#[napi]
pub fn docx_expand_image_caption_pairs(
    bytes: Uint8Array,
    caption: SourceLocator,
    items: Vec<ImageCaptionItem>,
    para_ids: Vec<String>,
) -> Result<Uint8Array> {
    let items: Vec<_> = items.into_iter().map(|item| (item.image.to_vec(), item.caption)).collect();
    anydoc::docx_expand_image_caption_pairs(&bytes, &caption.try_into()?, &items, &para_ids)
        .map(Into::into)
        .map_err(native_error)
}

#[napi(object)]
pub struct DocxHeaderNormalizationResult {
    pub bytes: Uint8Array,
    pub changed: bool,
    pub image_count: u32,
}

#[napi(object)]
pub struct DocxImagePaginationResult {
    pub bytes: Uint8Array,
    pub changed: bool,
    pub image_count: u32,
}

#[napi(object)]
pub struct DocxImageFitResult {
    pub bytes: Uint8Array,
    pub fitted: u32,
}

#[napi]
pub fn docx_normalize_fragmented_header(
    bytes: Uint8Array,
) -> Result<DocxHeaderNormalizationResult> {
    let (bytes, changed, image_count) =
        anydoc::docx_normalize_fragmented_header(&bytes).map_err(native_error)?;
    Ok(DocxHeaderNormalizationResult {
        bytes: bytes.into(),
        changed,
        image_count: image_count as u32,
    })
}

#[napi]
pub fn docx_split_images_into_pages(bytes: Uint8Array) -> Result<DocxImagePaginationResult> {
    let (bytes, changed, image_count) =
        anydoc::docx_split_images_into_pages(&bytes).map_err(native_error)?;
    Ok(DocxImagePaginationResult { bytes: bytes.into(), changed, image_count: image_count as u32 })
}

#[napi]
pub fn docx_fit_images(bytes: Uint8Array, width_emu: i64) -> Result<DocxImageFitResult> {
    let width_emu =
        u64::try_from(width_emu).map_err(|_| Error::from_reason("widthEmu must be positive"))?;
    let (bytes, fitted) = anydoc::docx_fit_images(&bytes, width_emu).map_err(native_error)?;
    Ok(DocxImageFitResult { bytes: bytes.into(), fitted: fitted as u32 })
}

#[napi]
pub fn pptx_noop(bytes: Uint8Array) -> Result<WriteResult> {
    anydoc::presentation::pptx_noop(&bytes).map(written).map_err(native_error)
}

#[napi]
pub fn pptx_replace_paragraph_text(
    bytes: Uint8Array,
    locator: SourceLocator,
    text: String,
) -> Result<WriteResult> {
    anydoc::presentation::pptx_replace_paragraph_text(&bytes, &locator.try_into()?, &text)
        .map(written)
        .map_err(native_error)
}

#[napi]
pub fn pptx_replace_text(
    bytes: Uint8Array,
    locator: SourceLocator,
    lines: Vec<String>,
) -> Result<WriteResult> {
    anydoc::presentation::pptx_replace_text(&bytes, &locator.try_into()?, &lines)
        .map(written)
        .map_err(native_error)
}

#[napi]
pub fn pptx_set_paragraph_level(
    bytes: Uint8Array,
    locator: SourceLocator,
    level: u32,
) -> Result<WriteResult> {
    anydoc::presentation::pptx_set_paragraph_level(&bytes, &locator.try_into()?, level)
        .map(written)
        .map_err(native_error)
}

#[napi]
pub fn pptx_replace_image(
    bytes: Uint8Array,
    locator: SourceLocator,
    replacement: Uint8Array,
) -> Result<WriteResult> {
    anydoc::presentation::pptx_replace_image(&bytes, &locator.try_into()?, &replacement)
        .map(written)
        .map_err(native_error)
}

#[napi]
pub fn pptx_set_notes(
    bytes: Uint8Array,
    locator: SourceLocator,
    lines: Vec<String>,
) -> Result<WriteResult> {
    anydoc::presentation::pptx_set_notes(&bytes, &locator.try_into()?, &lines)
        .map(written)
        .map_err(native_error)
}

#[napi]
pub fn pptx_set_slide_hidden(
    bytes: Uint8Array,
    locator: SourceLocator,
    hidden: bool,
) -> Result<WriteResult> {
    anydoc::presentation::pptx_set_slide_hidden(&bytes, &locator.try_into()?, hidden)
        .map(written)
        .map_err(native_error)
}

#[napi]
pub fn pptx_set_shape_hidden(
    bytes: Uint8Array,
    locator: SourceLocator,
    hidden: bool,
) -> Result<WriteResult> {
    anydoc::presentation::pptx_set_shape_hidden(&bytes, &locator.try_into()?, hidden)
        .map(written)
        .map_err(native_error)
}

#[napi]
pub fn pptx_set_fonts(
    bytes: Uint8Array,
    locator: SourceLocator,
    latin: Option<String>,
    east_asian: Option<String>,
) -> Result<WriteResult> {
    anydoc::presentation::pptx_set_fonts(
        &bytes,
        &locator.try_into()?,
        latin.as_deref(),
        east_asian.as_deref(),
    )
    .map(written)
    .map_err(native_error)
}

#[napi]
pub fn pptx_set_text_autofit(bytes: Uint8Array, locator: SourceLocator) -> Result<WriteResult> {
    anydoc::presentation::pptx_set_text_autofit(&bytes, &locator.try_into()?)
        .map(written)
        .map_err(native_error)
}

#[napi]
pub fn pptx_expand_shape_geometry(
    bytes: Uint8Array,
    locator: SourceLocator,
    percent: f64,
) -> Result<WriteResult> {
    anydoc::presentation::pptx_expand_shape_geometry(&bytes, &locator.try_into()?, percent)
        .map(written)
        .map_err(native_error)
}

#[napi]
pub fn pptx_set_shape_geometry(
    bytes: Uint8Array,
    locator: SourceLocator,
    x: i64,
    y: i64,
    width: i64,
    height: i64,
) -> Result<WriteResult> {
    let width = u64::try_from(width).map_err(|_| Error::from_reason("width must be positive"))?;
    let height =
        u64::try_from(height).map_err(|_| Error::from_reason("height must be positive"))?;
    anydoc::presentation::pptx_set_shape_geometry(&bytes, &locator.try_into()?, x, y, width, height)
        .map(written)
        .map_err(native_error)
}

#[napi]
pub fn pptx_delete_shape(bytes: Uint8Array, locator: SourceLocator) -> Result<WriteResult> {
    anydoc::presentation::pptx_delete_shape(&bytes, &locator.try_into()?)
        .map(written)
        .map_err(native_error)
}

/// Edit one chart-data cell in an XLSX workbook embedded in a PPTX.
#[napi]
pub fn pptx_set_embedded_chart_cell(
    bytes: Uint8Array,
    embedded: SourceLocator,
    sheet_name: String,
    address: String,
    value: String,
) -> Result<WriteResult> {
    anydoc::spreadsheet::pptx_edit_embedded_xlsx_cell_at(
        &bytes,
        &embedded.try_into()?,
        &sheet_name,
        &address,
        anydoc::spreadsheet::XlsxCellEdit::SetValue(anydoc::spreadsheet::XlsxValue::String(value)),
    )
    .map(written)
    .map_err(native_error)
}

/// Read addressable strings from chart rich text and string caches.
#[napi]
pub fn pptx_chart_text(bytes: Uint8Array) -> Result<Vec<PptxChartText>> {
    anydoc::presentation::pptx_chart_text(&bytes)
        .map(|items| {
            items
                .into_iter()
                .map(|item| PptxChartText {
                    locator: item.locator.into(),
                    kind: match item.kind {
                        anydoc::presentation::PptxChartTextKind::RichText => "richText",
                        anydoc::presentation::PptxChartTextKind::StringCache => "stringCache",
                    }
                    .into(),
                    value: item.value,
                })
                .collect()
        })
        .map_err(native_error)
}

#[napi]
pub fn pptx_replace_chart_text(
    bytes: Uint8Array,
    locator: SourceLocator,
    value: String,
) -> Result<WriteResult> {
    anydoc::presentation::pptx_replace_chart_text(&bytes, &locator.try_into()?, &value)
        .map(written)
        .map_err(native_error)
}

/// Fill categories and series of an existing editable chart.
#[napi]
pub fn pptx_fill_chart(
    bytes: Uint8Array,
    locator: SourceLocator,
    categories: Vec<String>,
    series: Vec<PptxChartSeriesFill>,
) -> Result<WriteResult> {
    anydoc::presentation::pptx_fill_chart(
        &bytes,
        &locator.try_into()?,
        &categories,
        &series
            .into_iter()
            .map(|one| anydoc::presentation::PptxChartSeriesFill {
                name: one.name,
                values: one.values,
            })
            .collect::<Vec<_>>(),
    )
    .map(written)
    .map_err(native_error)
}

/// Create an empty one-slide presentation.
#[napi]
pub fn pptx_create_blank() -> Result<Uint8Array> {
    anydoc::office_create::pptx_create_blank().map(Into::into).map_err(native_error)
}

/// Create one full-slide PNG picture per input image.
#[napi]
pub fn pptx_create_image_deck(
    png_slides: Vec<Uint8Array>,
    width_emu: i64,
    height_emu: i64,
) -> Result<Uint8Array> {
    let width =
        u64::try_from(width_emu).map_err(|_| Error::from_reason("width must be positive"))?;
    let height =
        u64::try_from(height_emu).map_err(|_| Error::from_reason("height must be positive"))?;
    let slides: Vec<Vec<u8>> = png_slides.into_iter().map(|bytes| bytes.to_vec()).collect();
    anydoc::office_create::pptx_create_image_deck(&slides, width, height)
        .map(Into::into)
        .map_err(native_error)
}

#[napi]
pub fn pptx_reorder_slide(
    bytes: Uint8Array,
    from_position: u32,
    to_position: u32,
) -> Result<WriteResult> {
    anydoc::presentation::pptx_reorder_slide(&bytes, from_position as usize, to_position as usize)
        .map(written)
        .map_err(native_error)
}

#[napi]
pub fn pptx_remove_slide(bytes: Uint8Array, slide: SourceLocator) -> Result<WriteResult> {
    anydoc::presentation::pptx_remove_slide(&bytes, &slide.try_into()?)
        .map(written)
        .map_err(native_error)
}

#[napi]
pub fn pptx_import_slide(
    bytes: Uint8Array,
    source_bytes: Uint8Array,
    source_slide: SourceLocator,
) -> Result<WriteResult> {
    anydoc::presentation::pptx_import_slide(&bytes, &source_bytes, &source_slide.try_into()?)
        .map(written)
        .map_err(native_error)
}

#[napi]
pub fn pptx_strip_revision_tracking(bytes: Uint8Array) -> Result<WriteResult> {
    anydoc::presentation::pptx_strip_revision_tracking(&bytes).map(written).map_err(native_error)
}

#[napi]
pub fn pptx_compact_slide_part_names(bytes: Uint8Array) -> Result<WriteResult> {
    anydoc::presentation::pptx_compact_slide_part_names(&bytes).map(written).map_err(native_error)
}

#[napi]
pub fn pptx_clear_character_spacing(
    bytes: Uint8Array,
    locator: SourceLocator,
) -> Result<WriteResult> {
    anydoc::presentation::pptx_clear_character_spacing(&bytes, &locator.try_into()?)
        .map(written)
        .map_err(native_error)
}

#[napi]
pub fn pptx_duplicate_slide(
    bytes: Uint8Array,
    locator: SourceLocator,
    new_slide_id: String,
    new_slide_number: u32,
) -> Result<WriteResult> {
    anydoc::presentation::pptx_duplicate_slide(
        &bytes,
        &locator.try_into()?,
        &new_slide_id,
        new_slide_number,
    )
    .map(written)
    .map_err(native_error)
}

#[napi]
pub fn xlsx_noop(bytes: Uint8Array) -> Result<WriteResult> {
    anydoc::spreadsheet::xlsx_noop(&bytes).map(written).map_err(native_error)
}

#[napi]
pub fn xlsx_set_string(
    bytes: Uint8Array,
    locator: SourceLocator,
    value: String,
) -> Result<WriteResult> {
    anydoc::spreadsheet::xlsx_edit_cell(
        &bytes,
        &locator.try_into()?,
        anydoc::spreadsheet::XlsxCellEdit::SetValue(anydoc::spreadsheet::XlsxValue::String(value)),
    )
    .map(written)
    .map_err(native_error)
}

#[napi]
pub fn xlsx_set_number(
    bytes: Uint8Array,
    locator: SourceLocator,
    value: f64,
) -> Result<WriteResult> {
    anydoc::spreadsheet::xlsx_edit_cell(
        &bytes,
        &locator.try_into()?,
        anydoc::spreadsheet::XlsxCellEdit::SetValue(anydoc::spreadsheet::XlsxValue::Number(value)),
    )
    .map(written)
    .map_err(native_error)
}

#[napi]
pub fn xlsx_set_boolean(
    bytes: Uint8Array,
    locator: SourceLocator,
    value: bool,
) -> Result<WriteResult> {
    anydoc::spreadsheet::xlsx_edit_cell(
        &bytes,
        &locator.try_into()?,
        anydoc::spreadsheet::XlsxCellEdit::SetValue(anydoc::spreadsheet::XlsxValue::Boolean(value)),
    )
    .map(written)
    .map_err(native_error)
}

#[napi]
pub fn xlsx_set_rich_text(
    bytes: Uint8Array,
    locator: SourceLocator,
    runs: Vec<XlsxRichTextRun>,
) -> Result<WriteResult> {
    let runs = runs
        .into_iter()
        .map(|run| anydoc::spreadsheet::XlsxRichTextRun {
            text: run.text,
            font_color: run.font_color,
        })
        .collect();
    anydoc::spreadsheet::xlsx_edit_cell(
        &bytes,
        &locator.try_into()?,
        anydoc::spreadsheet::XlsxCellEdit::SetValue(anydoc::spreadsheet::XlsxValue::RichText(runs)),
    )
    .map(written)
    .map_err(native_error)
}

#[napi]
pub fn xlsx_set_formula(
    bytes: Uint8Array,
    locator: SourceLocator,
    formula: String,
) -> Result<WriteResult> {
    anydoc::spreadsheet::xlsx_edit_cell(
        &bytes,
        &locator.try_into()?,
        anydoc::spreadsheet::XlsxCellEdit::SetFormula(formula),
    )
    .map(written)
    .map_err(native_error)
}

#[napi]
pub fn xlsx_clear(bytes: Uint8Array, locator: SourceLocator) -> Result<WriteResult> {
    anydoc::spreadsheet::xlsx_edit_cell(
        &bytes,
        &locator.try_into()?,
        anydoc::spreadsheet::XlsxCellEdit::Clear,
    )
    .map(written)
    .map_err(native_error)
}

#[napi]
pub fn xlsx_set_string_at(
    bytes: Uint8Array,
    sheet: SourceLocator,
    address: String,
    value: String,
) -> Result<WriteResult> {
    anydoc::spreadsheet::xlsx_edit_cell_at(
        &bytes,
        &sheet.try_into()?,
        &address,
        anydoc::spreadsheet::XlsxCellEdit::SetValue(anydoc::spreadsheet::XlsxValue::String(value)),
    )
    .map(written)
    .map_err(native_error)
}

#[napi]
pub fn xlsx_resize_table(
    bytes: Uint8Array,
    table: SourceLocator,
    reference: String,
) -> Result<WriteResult> {
    anydoc::spreadsheet::xlsx_resize_table(&bytes, &table.try_into()?, &reference)
        .map(written)
        .map_err(native_error)
}

#[napi]
pub fn xlsx_ensure_table_rows(
    bytes: Uint8Array,
    sheet: SourceLocator,
    table: SourceLocator,
    template_row: u32,
    row_count: u32,
) -> Result<WriteResult> {
    anydoc::spreadsheet::xlsx_ensure_table_rows(
        &bytes,
        &sheet.try_into()?,
        &table.try_into()?,
        template_row,
        row_count,
    )
    .map(written)
    .map_err(native_error)
}

#[napi]
pub fn xlsx_rename_sheet(
    bytes: Uint8Array,
    sheet: SourceLocator,
    new_name: String,
) -> Result<WriteResult> {
    anydoc::spreadsheet::xlsx_rename_sheet(&bytes, &sheet.try_into()?, &new_name)
        .map(written)
        .map_err(native_error)
}

#[napi]
pub fn xlsx_set_sheet_visibility(
    bytes: Uint8Array,
    sheet: SourceLocator,
    visibility: String,
) -> Result<WriteResult> {
    anydoc::spreadsheet::xlsx_set_sheet_visibility(
        &bytes,
        &sheet.try_into()?,
        build_visibility(Some(visibility))?,
    )
    .map(written)
    .map_err(native_error)
}

#[napi]
pub fn xlsx_style_cell_at(
    bytes: Uint8Array,
    sheet: SourceLocator,
    address: String,
    fill_color: Option<String>,
    wrap_text: bool,
) -> Result<WriteResult> {
    anydoc::spreadsheet::xlsx_style_cell_at(
        &bytes,
        &sheet.try_into()?,
        &address,
        fill_color.as_deref(),
        wrap_text,
    )
    .map(written)
    .map_err(native_error)
}

#[napi]
pub fn xlsx_set_column_width(
    bytes: Uint8Array,
    sheet: SourceLocator,
    column: u32,
    width: f64,
) -> Result<WriteResult> {
    anydoc::spreadsheet::xlsx_set_column_width(&bytes, &sheet.try_into()?, column, width)
        .map(written)
        .map_err(native_error)
}

#[napi]
pub fn xlsx_batch_edit(
    bytes: Uint8Array,
    cell_edits: Vec<XlsxBatchCellEdit>,
    column_widths: Vec<XlsxBatchColumnWidth>,
) -> Result<WriteResult> {
    let cell_edits = cell_edits
        .into_iter()
        .map(|item| {
            let edit = if item.clear.unwrap_or(false) {
                anydoc::spreadsheet::XlsxCellEdit::Clear
            } else if let Some(formula) = item.formula {
                anydoc::spreadsheet::XlsxCellEdit::SetFormula(formula)
            } else {
                anydoc::spreadsheet::XlsxCellEdit::SetValue(anydoc::spreadsheet::XlsxValue::String(
                    item.text.unwrap_or_default(),
                ))
            };
            Ok(anydoc::spreadsheet::XlsxBatchCellEdit {
                sheet: item.sheet.try_into()?,
                address: item.address,
                edit,
                fill_color: item.fill_color,
                wrap_text: item.wrap_text.unwrap_or(false),
            })
        })
        .collect::<Result<Vec<_>>>()?;
    let column_widths = column_widths
        .into_iter()
        .map(|item| {
            Ok(anydoc::spreadsheet::XlsxBatchColumnWidth {
                sheet: item.sheet.try_into()?,
                column: item.column,
                width: item.width,
            })
        })
        .collect::<Result<Vec<_>>>()?;
    anydoc::spreadsheet::xlsx_batch_edit(&bytes, &cell_edits, &column_widths)
        .map(written)
        .map_err(native_error)
}

#[napi]
pub fn xlsx_add_sheet(
    bytes: Uint8Array,
    workbook: SourceLocator,
    name: String,
) -> Result<WriteResult> {
    anydoc::spreadsheet::xlsx_add_sheet(&bytes, &workbook.try_into()?, &name)
        .map(written)
        .map_err(native_error)
}

fn required<T>(value: Option<T>, field: &str, operation: &str) -> Result<T> {
    value.ok_or_else(|| Error::from_reason(format!("{operation} requires {field}")))
}

fn structural(operation: &str) -> bool {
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
/// through `anydoc::spreadsheet::xlsx_batch_edit`.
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
fn xlsx_cell_batchable(operation: &str) -> bool {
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
) -> Result<(model::SourceLocator, String)> {
    let creating = operation == "xlsxSetStringAt";
    if creating {
        if locator.format != "xlsx"
            || locator.kind != model::SourceNodeKind::Sheet
            || !locator.part.starts_with("xl/worksheets/")
        {
            return Err(native_error(anydoc::ConvertError::Unsupported(
                "cell creation requires a reader-produced XLSX sheet locator".into(),
            )));
        }
    } else {
        if locator.format != "xlsx" || locator.kind != model::SourceNodeKind::Cell {
            return Err(native_error(anydoc::ConvertError::Unsupported(
                "spreadsheet writing is available only for reader-produced XLSX cell locators"
                    .into(),
            )));
        }
        if locator.native_id.is_none() {
            return Err(native_error(anydoc::ConvertError::Malformed {
                part: None,
                detail: "XLSX cell locator has no A1 address".into(),
            }));
        }
        if !locator.part.starts_with("xl/worksheets/") {
            return Err(native_error(anydoc::ConvertError::Malformed {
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
) -> Result<anydoc::spreadsheet::XlsxBatchCellEdit> {
    use anydoc::spreadsheet::{XlsxCellEdit, XlsxValue};
    let locator: model::SourceLocator = required(edit.locator, "locator", operation)?.try_into()?;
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
    Ok(anydoc::spreadsheet::XlsxBatchCellEdit {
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
    pending: &mut Vec<anydoc::spreadsheet::XlsxBatchCellEdit>,
    preservation: &mut Vec<PreservationEntry>,
) -> Result<()> {
    if pending.is_empty() {
        return Ok(());
    }
    let value =
        anydoc::spreadsheet::xlsx_batch_edit(current, pending, &[]).map_err(native_error)?;
    *current = value.0;
    *preservation = ledger(value.1);
    pending.clear();
    Ok(())
}

/// Apply edits in the supplied order. A structural edit must be the final edit:
/// it can invalidate source-order paths, so accepting a later locator would be
/// pretending stale evidence was safe.
#[napi]
pub fn apply_edits(bytes: Uint8Array, edits: Vec<BatchEdit>) -> Result<WriteResult> {
    let (bytes, preservation) = apply_edits_bytes(&bytes, edits)?;
    Ok(WriteResult { bytes: bytes.into(), preservation })
}

/// The whole of [`apply_edits`] over plain bytes, so its cost is testable
/// without a JavaScript environment.
///
/// A run of consecutive XLSX cell edits crosses the archive once. Runs are
/// consecutive only, so the supplied order still decides the result.
fn apply_edits_bytes(
    bytes: &[u8],
    edits: Vec<BatchEdit>,
) -> Result<(Vec<u8>, Vec<PreservationEntry>)> {
    let mut current = bytes.to_vec();
    let mut preservation = Vec::new();
    let mut pending: Vec<anydoc::spreadsheet::XlsxBatchCellEdit> = Vec::new();
    let edit_count = edits.len();
    for (index, mut edit) in edits.into_iter().enumerate() {
        let operation = std::mem::take(&mut edit.operation);
        if structural(&operation) && index + 1 != edit_count {
            return Err(Error::from_reason(format!(
                "stale locator risk: structural edit {operation} at index {index} must be final"
            )));
        }
        if xlsx_cell_batchable(&operation) {
            pending.push(xlsx_batch_item(&operation, edit)?);
            continue;
        }
        flush_xlsx_cells(&mut current, &mut pending, &mut preservation)?;
        let locator = || -> Result<model::SourceLocator> {
            required(edit.locator.clone(), "locator", &operation)?.try_into()
        };
        let docx = operation.starts_with("docx");
        if docx {
            preservation.clear();
        }
        current = match operation.as_str() {
            "docxReplaceRunText" => anydoc::docx_replace_run_text(
                &current,
                &locator()?,
                &required(edit.text, "text", &operation)?,
            )
            .map_err(native_error)?,
            "docxReplaceParagraphMarked" => anydoc::docx_replace_paragraph_marked(
                &current,
                &locator()?,
                &required(edit.text, "text", &operation)?,
            )
            .map_err(native_error)?,
            "docxTrackParagraphReplacement" => anydoc::docx_track_paragraph_replacement(
                &current,
                &locator()?,
                &required(edit.original, "original", &operation)?,
                &required(edit.text, "text", &operation)?,
                &required(edit.author, "author", &operation)?,
                &required(edit.date, "date", &operation)?,
            )
            .map_err(native_error)?,
            "docxAcceptAllTrackedChanges" => {
                anydoc::docx_accept_all_tracked_changes(&current).map_err(native_error)?
            }
            "docxRejectAllTrackedChanges" => {
                anydoc::docx_reject_all_tracked_changes(&current).map_err(native_error)?
            }
            "docxDeleteParagraph" => {
                anydoc::docx_delete_paragraph(&current, &locator()?).map_err(native_error)?
            }
            "docxDeleteSection" => anydoc::docx_delete_section(
                &current,
                &locator()?,
                &required(edit.heading_style, "headingStyle", &operation)?,
            )
            .map_err(native_error)?,
            "docxDeleteBetween" => anydoc::docx_delete_between(
                &current,
                &locator()?,
                &required(edit.end_texts, "endTexts", &operation)?,
                &required(edit.heading_style, "headingStyle", &operation)?,
            )
            .map_err(native_error)?,
            "docxSetParagraphLevel" => anydoc::docx_set_paragraph_level(
                &current,
                &locator()?,
                required(edit.level, "level", &operation)?,
            )
            .map_err(native_error)?,
            "docxInsertParagraphAfter" => anydoc::docx_insert_paragraph_after(
                &current,
                &locator()?,
                &required(edit.para_id, "paraId", &operation)?,
                &required(edit.text, "text", &operation)?,
            )
            .map_err(native_error)?,
            "docxReplaceImage" => anydoc::docx_replace_image(
                &current,
                &locator()?,
                &required(edit.replacement, "replacement", &operation)?,
            )
            .map_err(native_error)?,
            "docxFillTableRowCells" => anydoc::docx_fill_table_row_cells(
                &current,
                &locator()?,
                &required(edit.cells, "cells", &operation)?,
            )
            .map_err(native_error)?,
            "docxExpandTableRowGroup" => {
                let rows = required(edit.rows, "rows", &operation)?
                    .into_iter()
                    .map(|row| row.cells)
                    .collect::<Vec<_>>();
                anydoc::docx_expand_table_row_group(
                    &current,
                    &locator()?,
                    &required(edit.member_rows, "memberRows", &operation)?,
                    &rows,
                    &required(edit.para_ids, "paraIds", &operation)?,
                )
                .map_err(native_error)?
            }
            "docxExpandParagraphGroup" => {
                let locators = required(edit.locators, "locators", &operation)?
                    .into_iter()
                    .map(TryInto::try_into)
                    .collect::<Result<Vec<model::SourceLocator>>>()?;
                let values = required(edit.values, "values", &operation)?
                    .into_iter()
                    .map(|value| (value.para_id, value.text))
                    .collect::<Vec<_>>();
                anydoc::docx_expand_paragraph_group(&current, &locators, &values)
                    .map_err(native_error)?
            }
            "docxExpandImageCaptionPairs" => {
                let items = required(edit.items, "items", &operation)?
                    .into_iter()
                    .map(|item| (item.image.to_vec(), item.caption))
                    .collect::<Vec<_>>();
                anydoc::docx_expand_image_caption_pairs(
                    &current,
                    &locator()?,
                    &items,
                    &required(edit.para_ids, "paraIds", &operation)?,
                )
                .map_err(native_error)?
            }
            "pptxReplaceParagraphText" => {
                let value = anydoc::presentation::pptx_replace_paragraph_text(
                    &current,
                    &locator()?,
                    &required(edit.text, "text", &operation)?,
                )
                .map_err(native_error)?;
                preservation = ledger(value.1);
                value.0
            }
            "pptxReplaceText" => {
                let value = anydoc::presentation::pptx_replace_text(
                    &current,
                    &locator()?,
                    &required(edit.lines, "lines", &operation)?,
                )
                .map_err(native_error)?;
                preservation = ledger(value.1);
                value.0
            }
            "pptxSetParagraphLevel" => {
                let value = anydoc::presentation::pptx_set_paragraph_level(
                    &current,
                    &locator()?,
                    required(edit.level, "level", &operation)?,
                )
                .map_err(native_error)?;
                preservation = ledger(value.1);
                value.0
            }
            "pptxReplaceImage" => {
                let value = anydoc::presentation::pptx_replace_image(
                    &current,
                    &locator()?,
                    &required(edit.replacement, "replacement", &operation)?,
                )
                .map_err(native_error)?;
                preservation = ledger(value.1);
                value.0
            }
            "pptxSetNotes" => {
                let value = anydoc::presentation::pptx_set_notes(
                    &current,
                    &locator()?,
                    &required(edit.lines, "lines", &operation)?,
                )
                .map_err(native_error)?;
                preservation = ledger(value.1);
                value.0
            }
            "pptxSetSlideHidden" => {
                let value = anydoc::presentation::pptx_set_slide_hidden(
                    &current,
                    &locator()?,
                    required(edit.hidden, "hidden", &operation)?,
                )
                .map_err(native_error)?;
                preservation = ledger(value.1);
                value.0
            }
            "pptxSetShapeHidden" => {
                let value = anydoc::presentation::pptx_set_shape_hidden(
                    &current,
                    &locator()?,
                    required(edit.hidden, "hidden", &operation)?,
                )
                .map_err(native_error)?;
                preservation = ledger(value.1);
                value.0
            }
            "pptxSetFonts" => {
                let value = anydoc::presentation::pptx_set_fonts(
                    &current,
                    &locator()?,
                    edit.latin.as_deref(),
                    edit.east_asian.as_deref(),
                )
                .map_err(native_error)?;
                preservation = ledger(value.1);
                value.0
            }
            "pptxSetTextAutofit" => {
                let value = anydoc::presentation::pptx_set_text_autofit(&current, &locator()?)
                    .map_err(native_error)?;
                preservation = ledger(value.1);
                value.0
            }
            "pptxExpandShapeGeometry" => {
                let value = anydoc::presentation::pptx_expand_shape_geometry(
                    &current,
                    &locator()?,
                    required(edit.percent, "percent", &operation)?,
                )
                .map_err(native_error)?;
                preservation = ledger(value.1);
                value.0
            }
            "pptxClearCharacterSpacing" => {
                let value =
                    anydoc::presentation::pptx_clear_character_spacing(&current, &locator()?)
                        .map_err(native_error)?;
                preservation = ledger(value.1);
                value.0
            }
            "pptxDuplicateSlide" => {
                let value = anydoc::presentation::pptx_duplicate_slide(
                    &current,
                    &locator()?,
                    &required(edit.new_slide_id, "newSlideId", &operation)?,
                    required(edit.new_slide_number, "newSlideNumber", &operation)?,
                )
                .map_err(native_error)?;
                preservation = ledger(value.1);
                value.0
            }
            "pptxFillChart" => {
                let series = required(edit.series, "series", &operation)?
                    .into_iter()
                    .map(|one| anydoc::presentation::PptxChartSeriesFill {
                        name: one.name,
                        values: one.values,
                    })
                    .collect::<Vec<_>>();
                let value = anydoc::presentation::pptx_fill_chart(
                    &current,
                    &locator()?,
                    &required(edit.categories, "categories", &operation)?,
                    &series,
                )
                .map_err(native_error)?;
                preservation = ledger(value.1);
                value.0
            }
            "pptxReplaceChartText" => {
                let value = anydoc::presentation::pptx_replace_chart_text(
                    &current,
                    &locator()?,
                    &required(edit.text, "text", &operation)?,
                )
                .map_err(native_error)?;
                preservation = ledger(value.1);
                value.0
            }
            "xlsxResizeTable" => {
                let value = anydoc::spreadsheet::xlsx_resize_table(
                    &current,
                    &locator()?,
                    &required(edit.reference, "reference", &operation)?,
                )
                .map_err(native_error)?;
                preservation = ledger(value.1);
                value.0
            }
            "xlsxSetSheetHidden" => {
                let visibility = if let Some(text) = edit.text {
                    build_visibility(Some(text))?
                } else if required(edit.hidden, "hidden", &operation)? {
                    model::SpreadsheetSheetVisibility::Hidden
                } else {
                    model::SpreadsheetSheetVisibility::Visible
                };
                let value = anydoc::spreadsheet::xlsx_set_sheet_visibility(
                    &current,
                    &locator()?,
                    visibility,
                )
                .map_err(native_error)?;
                preservation = ledger(value.1);
                value.0
            }
            _ => {
                return Err(Error::from_reason(format!(
                    "unknown batch edit operation: {operation}"
                )));
            }
        };
    }
    flush_xlsx_cells(&mut current, &mut pending, &mut preservation)?;
    Ok((current, preservation))
}

#[cfg(test)]
mod tests {
    //! Cost proofs for the binding's two hot paths.
    //!
    //! * `batched_cell_edits_stay_proportional` doubles the edit count and
    //!   fails when a doubling costs more than 2.5x. A batch crosses the
    //!   archive once, so the added cost is the cells, not the package.
    //! * `a_batch_costs_far_less_than_single_edit_round_trips` measures the
    //!   same edits one call at a time and holds the batch well under them.
    //! * `many_cell_edits_apply_within_a_bounded_time` gives 20,000 edits a
    //!   single-digit-second budget on a worker thread and ends the run after
    //!   20 seconds rather than leaving a runaway edit burning a core.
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
        use anydoc::spreadsheet::{XlsxBuildCell, XlsxBuildSheet, XlsxBuildWorkbook, XlsxValue};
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
        anydoc::spreadsheet::xlsx_build(&XlsxBuildWorkbook {
            sheets: vec![XlsxBuildSheet { name: "Data".into(), rows, ..XlsxBuildSheet::default() }],
            styles: Vec::new(),
        })
        .expect("the generated workbook is valid")
    }

    /// Every cell locator of the first worksheet, in source order.
    fn cell_locators(bytes: &[u8]) -> Vec<SourceLocator> {
        anydoc::to_document_with_source(bytes, Some(anydoc::Format::Excel))
            .expect("the generated workbook parses")
            .source
            .nodes
            .into_iter()
            .filter(|node| {
                node.locator.kind == model::SourceNodeKind::Cell
                    && node.locator.part == "xl/worksheets/sheet1.xml"
            })
            .map(|node| node.locator.into())
            .collect()
    }

    fn set_string(locator: SourceLocator, text: &str) -> BatchEdit {
        BatchEdit {
            operation: "xlsxSetString".into(),
            locator: Some(locator),
            text: Some(text.into()),
            ..BatchEdit::default()
        }
    }

    /// The A1 address of a cell locator, read back through the opaque token.
    fn address(locator: &SourceLocator) -> String {
        decode_locator(&locator.opaque)
            .expect("the token round-trips")
            .native_id
            .expect("a cell locator carries its address")
    }

    /// The raw value the reopened workbook holds at each address.
    fn values(bytes: &[u8]) -> std::collections::BTreeMap<String, String> {
        anydoc::to_document_with_source(bytes, Some(anydoc::Format::Excel))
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
    fn batch(bytes: &[u8], locators: &[SourceLocator], count: usize) -> Duration {
        let edits: Vec<BatchEdit> = locators
            .iter()
            .take(count)
            .enumerate()
            .map(|(index, locator)| set_string(locator.clone(), &format!("edited {index}")))
            .collect();
        let started = Instant::now();
        let (output, _) = apply_edits_bytes(bytes, edits).expect("the batch applies");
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
                .map(|(index, locator)| set_string(locator.clone(), &format!("edited {index}")))
                .collect();
            apply_edits_bytes(&input, edits).expect("the batch applies").0
        };

        let mut sequential = input.clone();
        for (index, locator) in locators.iter().take(40).enumerate() {
            let target = decode_locator(&locator.opaque).expect("the token round-trips");
            sequential = anydoc::spreadsheet::xlsx_edit_cell(
                &sequential,
                &target,
                anydoc::spreadsheet::XlsxCellEdit::SetValue(
                    anydoc::spreadsheet::XlsxValue::String(format!("edited {index}")),
                ),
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
        let (output, _) = apply_edits_bytes(
            &input,
            vec![set_string(first.clone(), "first"), set_string(first.clone(), "last")],
        )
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
        let sheet = anydoc::to_document_with_source(&input, Some(anydoc::Format::Excel))
            .expect("the generated workbook parses")
            .source
            .nodes
            .into_iter()
            .find(|node| node.locator.kind == model::SourceNodeKind::Sheet)
            .expect("the workbook has a sheet")
            .locator;
        let hide = BatchEdit {
            operation: "xlsxSetSheetHidden".into(),
            locator: Some(sheet.into()),
            hidden: Some(false),
            ..BatchEdit::default()
        };
        let (output, _) = apply_edits_bytes(
            &input,
            vec![set_string(first.clone(), "before"), hide, set_string(first.clone(), "after")],
        )
        .expect("the split batch applies");
        assert_eq!(values(&output).get(&address(&first)).map(String::as_str), Some("after"));
    }

    #[test]
    fn projection_names_keep_their_previous_spelling() {
        // The previous boundary spelled these with a per-item `format!` plus
        // `to_ascii_lowercase`. The static names must read the same.
        for role in [model::NormalizedTextRole::Content, model::NormalizedTextRole::ListLabel] {
            assert_eq!(role_name(role), format!("{role:?}").to_ascii_lowercase());
        }
        for kind in [model::SyntheticTextKind::ListLabel, model::SyntheticTextKind::HeadingNumber] {
            assert_eq!(synthetic_kind_name(kind), format!("{kind:?}").to_ascii_lowercase());
        }
        for kind in [
            model::SourceLossKind::Flattened,
            model::SourceLossKind::Skipped,
            model::SourceLossKind::Partial,
        ] {
            assert_eq!(loss_kind_name(kind), format!("{kind:?}").to_ascii_lowercase());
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
                    bytes += encode_locator(locator).len() + role_name(locator_role(locator)).len();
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

    #[test]
    fn many_locators_project_within_a_bounded_time() {
        // 2,000,000 locators, the boundary a very large deck or workbook
        // crosses in one parse.
        let budget = Duration::from_secs(9);
        let _timed = timed();
        let (tx, rx) = mpsc::channel();
        std::thread::spawn(move || {
            let input = locators(2_000_000);
            let started = Instant::now();
            let bytes: usize = input.iter().map(|one| encode_locator(one).len()).sum();
            let _ = tx.send((bytes, started.elapsed()));
        });
        let Ok((bytes, elapsed)) = rx.recv_timeout(KILL_AFTER) else {
            eprintln!("2,000,000 locators did not project within {KILL_AFTER:?}; ending the run");
            std::process::exit(1);
        };
        println!("2,000,000 locators: {elapsed:?} ({bytes} token bytes)");
        assert!(
            elapsed < budget,
            "2,000,000 locators took {elapsed:?}, over the {budget:?} budget"
        );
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
        for (index, locator) in locators.iter().take(count).enumerate() {
            let target = decode_locator(&locator.opaque).expect("the token round-trips");
            current = anydoc::spreadsheet::xlsx_edit_cell(
                &current,
                &target,
                anydoc::spreadsheet::XlsxCellEdit::SetValue(
                    anydoc::spreadsheet::XlsxValue::String(format!("edited {index}")),
                ),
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
