//! The full native-evidence and lossless-writer surface, over WebAssembly.
//!
//! Every function here mirrors the Node (napi) binding of the same name: the
//! same arguments in the same order, the same field spellings, and the same
//! errors. Behaviour lives in `anydoc::bindings`; this file is type
//! conversion only.
//!
//! Structured values cross the boundary as plain JS objects through serde.
//! Byte fields are `Uint8Array` on both sides.

use serde::{Deserialize, Serialize};
use wasm_bindgen::prelude::*;

use anydoc::bindings::{self, BindingError};
use anydoc::model;

use crate::Format;

/// The thrown value: a JS `Error` carrying the crate's message, with the
/// variant name on `code` for callers to branch on.
pub(crate) fn convert_error(error: anydoc::ConvertError) -> JsValue {
    let thrown = js_sys::Error::new(&error.to_string());
    // Only fails on a non-object target, which `thrown` is not.
    let _ =
        js_sys::Reflect::set(&thrown, &JsValue::from_str("code"), &JsValue::from_str(error.code()));
    thrown.into()
}

/// The thrown value for every function in this file, spelled exactly as the
/// Node binding spells it: `code: message`, on a plain `Error`.
///
/// This is deliberately not `convert_error`. `toMarkdownBytes` and
/// `toDocument` publish the code on `error.code` and leave the message alone;
/// the backing publishes it in the message. Both bindings have always done it
/// that way, and a caller matching on either text must not see a new one.
fn native_error(error: anydoc::ConvertError) -> JsValue {
    js_sys::Error::new(&format!("{}: {error}", error.code())).into()
}

/// A request mistake throws its own message and nothing added: the request was
/// wrong rather than the document. A core failure throws what every other
/// backing call throws.
fn binding_error(error: BindingError) -> JsValue {
    match error {
        BindingError::Request(message) => js_sys::Error::new(&message).into(),
        BindingError::Convert(error) => native_error(error),
    }
}

fn invalid(message: impl std::fmt::Display) -> JsValue {
    js_sys::Error::new(&message.to_string()).into()
}

fn from_js<T: for<'de> Deserialize<'de>>(value: JsValue) -> Result<T, JsValue> {
    serde_wasm_bindgen::from_value(value).map_err(invalid)
}

fn to_js<T: Serialize>(value: &T) -> Result<JsValue, JsValue> {
    serde_wasm_bindgen::to_value(value).map_err(invalid)
}

// ---------------------------------------------------------------------------
// Locators
// ---------------------------------------------------------------------------

/// Durable, versioned mutation address. Callers store and return `opaque`
/// unchanged; the display fields exist to read, not to rebuild it from.
#[derive(Serialize)]
#[serde(rename_all = "camelCase")]
pub struct SourceLocator {
    pub opaque: String,
    pub format: String,
    pub part: String,
    pub kind: String,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub native_id: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub native_name: Option<String>,
    pub path: Vec<u32>,
}

impl From<model::SourceLocator> for SourceLocator {
    fn from(value: model::SourceLocator) -> Self {
        Self {
            opaque: bindings::encode_locator(&value),
            format: value.format,
            part: value.part,
            kind: bindings::source_node_kind_name(value.kind).into(),
            native_id: value.native_id,
            native_name: value.native_name,
            path: value.path,
        }
    }
}

/// The locator a caller hands back. Only `opaque` is read: the display fields
/// cannot be trusted to still address the same node.
#[derive(Deserialize)]
struct LocatorArg {
    opaque: String,
}

fn decode(value: JsValue) -> Result<model::SourceLocator, JsValue> {
    let arg: LocatorArg = from_js(value)?;
    bindings::decode_locator(&arg.opaque).map_err(binding_error)
}

fn decode_all(value: JsValue) -> Result<Vec<model::SourceLocator>, JsValue> {
    let args: Vec<LocatorArg> = from_js(value)?;
    args.into_iter()
        .map(|arg| bindings::decode_locator(&arg.opaque).map_err(binding_error))
        .collect()
}

// ---------------------------------------------------------------------------
// Write results
// ---------------------------------------------------------------------------

/// One package part's preservation verdict.
#[derive(Serialize)]
#[serde(rename_all = "camelCase")]
pub struct PreservationEntry {
    pub part: String,
    pub byte_identical: bool,
    pub reason: String,
}

impl From<anydoc::spreadsheet::PreservationEntry> for PreservationEntry {
    fn from(entry: anydoc::spreadsheet::PreservationEntry) -> Self {
        Self { part: entry.part, byte_identical: entry.byte_identical, reason: entry.reason }
    }
}

/// Written package bytes with the account of what stayed byte-identical.
#[derive(Serialize)]
#[serde(rename_all = "camelCase")]
pub struct WriteResult {
    pub bytes: serde_bytes::ByteBuf,
    pub preservation: Vec<PreservationEntry>,
}

fn written(value: (Vec<u8>, anydoc::spreadsheet::PreservationLedger)) -> Result<JsValue, JsValue> {
    to_js(&WriteResult {
        bytes: serde_bytes::ByteBuf::from(value.0),
        preservation: value.1.entries.into_iter().map(Into::into).collect(),
    })
}

fn plain(value: Result<Vec<u8>, anydoc::ConvertError>) -> Result<Box<[u8]>, JsValue> {
    value.map(Vec::into_boxed_slice).map_err(native_error)
}

// ---------------------------------------------------------------------------
// Native evidence
// ---------------------------------------------------------------------------

/// One entry in a lossless pre-order representation of a native XML tree.
/// `depth` reconstructs parentage and array order preserves mixed content.
#[derive(Serialize)]
#[serde(rename_all = "camelCase")]
pub struct NativeXmlNode {
    pub kind: String,
    pub depth: u32,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub namespace: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub name: Option<String>,
    pub attributes: Vec<NativeXmlAttribute>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub text: Option<String>,
}

/// One attribute of a native XML element.
#[derive(Serialize)]
#[serde(rename_all = "camelCase")]
pub struct NativeXmlAttribute {
    #[serde(skip_serializing_if = "Option::is_none")]
    pub namespace: Option<String>,
    pub name: String,
    pub value: String,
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

/// Shape or slide geometry in English Metric Units.
#[derive(Serialize)]
#[serde(rename_all = "camelCase")]
pub struct PptxTransform {
    pub x: i64,
    pub y: i64,
    pub cx: i64,
    pub cy: i64,
}

/// Fully resolved cell formatting.
#[derive(Serialize)]
#[serde(rename_all = "camelCase")]
pub struct SpreadsheetCellStyle {
    pub number_format: String,
    pub font_name: String,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub font_size: Option<f64>,
    pub bold: bool,
    pub italic: bool,
    pub fill: String,
    pub border: String,
    pub horizontal_alignment: String,
    pub vertical_alignment: String,
    pub wrap_text: bool,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub locked: Option<bool>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub hidden: Option<bool>,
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

/// Stable, versioned evidence object. Fields which do not apply to `kind` are
/// absent. This deliberately mirrors the Rust evidence model without exposing
/// Rust's Debug format as an API.
#[derive(Serialize, Default)]
#[serde(rename_all = "camelCase")]
pub struct SourceMetadata {
    pub schema_version: u32,
    pub kind: String,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub native_nodes: Option<Vec<NativeXmlNode>>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub relationship_id: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub media_part: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub embedded: Option<bool>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub format: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub capabilities: Option<Vec<String>>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub order: Option<u32>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub name: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub visibility: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub protected: Option<bool>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub data_validation_count: Option<u32>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub address: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub raw_value: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub displayed_value: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub value_type: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub formula: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub cached_value: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub style_index: Option<u32>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub style: Option<SpreadsheetCellStyle>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub row: Option<u32>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub height: Option<f64>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub hidden: Option<bool>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub outline_level: Option<u32>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub min: Option<u32>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub max: Option<u32>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub width: Option<f64>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub local_sheet_id: Option<u32>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub display_name: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub reference: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub subject: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub relationship_type: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub shape_kind: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub transform: Option<PptxTransform>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub slide_transform: Option<PptxTransform>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub fill_nodes: Option<Vec<NativeXmlNode>>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub preset_geometry: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub paragraph_style: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub list_level: Option<u32>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub placeholder_type: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub placeholder_index: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub chart_type: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub category_count: Option<u32>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub series_count: Option<u32>,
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
        M::Sheet { order, name, visibility, protected, data_validation_count } => {
            out.kind = "sheet".into();
            out.order = Some(order);
            out.name = Some(name);
            out.visibility = Some(bindings::sheet_visibility_name(visibility).into());
            out.protected = Some(protected);
            out.data_validation_count = Some(data_validation_count);
        }
        M::Cell(cell) => {
            out.kind = "cell".into();
            out.address = Some(cell.address);
            out.raw_value = Some(cell.raw_value);
            out.displayed_value = Some(cell.displayed_value);
            out.value_type = Some(bindings::spreadsheet_value_type_name(cell.value_type).into());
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
        M::SpreadsheetTable { name, display_name, reference, .. } => {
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

/// One addressable native node with its text and evidence.
#[derive(Serialize)]
#[serde(rename_all = "camelCase")]
pub struct SourceNode {
    pub locator: SourceLocator,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub text: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub metadata: Option<SourceMetadata>,
}

/// Where a stretch of normalized text came from.
#[derive(Serialize)]
#[serde(rename_all = "camelCase")]
pub struct ProjectionOrigin {
    /// direct, synthetic, or composite.
    pub kind: String,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub source: Option<SourceLocator>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub sources: Option<Vec<SourceLocator>>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub synthetic_kind: Option<String>,
}

/// One stretch of a paragraph's normalized text and its origin.
#[derive(Serialize)]
#[serde(rename_all = "camelCase")]
pub struct TextProjection {
    pub paragraph: SourceLocator,
    pub role: String,
    pub start: u32,
    pub end: u32,
    pub origin: ProjectionOrigin,
}

/// One native feature the normalized model could not carry whole.
#[derive(Serialize)]
#[serde(rename_all = "camelCase")]
pub struct SourceLoss {
    #[serde(skip_serializing_if = "Option::is_none")]
    pub owner: Option<SourceLocator>,
    pub kind: String,
    pub feature: String,
}

/// The normalized document with its durable native locators and loss ledger.
#[derive(Serialize)]
#[serde(rename_all = "camelCase")]
pub struct DocumentWithSource {
    pub document: crate::Document,
    pub nodes: Vec<SourceNode>,
    pub projections: Vec<TextProjection>,
    pub losses: Vec<SourceLoss>,
}

/// Parse normalized content with its durable native locators and loss ledger.
#[wasm_bindgen(js_name = toDocumentWithSource, unchecked_return_type = "DocumentWithSource")]
pub fn to_document_with_source(bytes: &[u8], format: Option<Format>) -> Result<JsValue, JsValue> {
    let value = anydoc::to_document_with_source(bytes, format.map(anydoc::Format::from))
        .map_err(native_error)?;
    to_js(&DocumentWithSource {
        document: crate::Document::from(value.document),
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
                role: bindings::normalized_text_role_name(projection.target.role).into(),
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
                        synthetic_kind: Some(bindings::synthetic_text_kind_name(kind).into()),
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
                kind: bindings::source_loss_kind_name(loss.kind).into(),
                feature: loss.feature,
            })
            .collect(),
    })
}

// ---------------------------------------------------------------------------
// applyEdits
// ---------------------------------------------------------------------------

/// One `paraId` and the text its cloned paragraph carries.
#[derive(Deserialize)]
#[serde(rename_all = "camelCase")]
struct ParagraphValueArg {
    para_id: String,
    text: String,
}

/// One image and the caption beneath it.
#[derive(Deserialize)]
#[serde(rename_all = "camelCase")]
struct ImageCaptionItemArg {
    image: serde_bytes::ByteBuf,
    caption: String,
}

/// One replacement row; `null` leaves a cell untouched.
#[derive(Deserialize)]
#[serde(rename_all = "camelCase")]
struct OptionalTextRowArg {
    cells: Vec<Option<String>>,
}

/// One chart series and its values.
#[derive(Deserialize)]
#[serde(rename_all = "camelCase")]
struct ChartSeriesFillArg {
    name: String,
    values: Vec<f64>,
}

/// One edit in an ordered transaction. `operation` selects the fields used.
/// Locators must be copied unchanged from source evidence.
#[derive(Deserialize, Default)]
#[serde(rename_all = "camelCase", default)]
struct BatchEditArg {
    operation: String,
    locator: Option<LocatorArg>,
    locators: Option<Vec<LocatorArg>>,
    text: Option<String>,
    original: Option<String>,
    author: Option<String>,
    date: Option<String>,
    lines: Option<Vec<String>>,
    level: Option<u32>,
    hidden: Option<bool>,
    replacement: Option<serde_bytes::ByteBuf>,
    latin: Option<String>,
    east_asian: Option<String>,
    percent: Option<f64>,
    para_id: Option<String>,
    new_slide_id: Option<String>,
    new_slide_number: Option<u32>,
    number: Option<f64>,
    boolean: Option<bool>,
    cells: Option<Vec<Option<String>>>,
    member_rows: Option<Vec<u32>>,
    rows: Option<Vec<OptionalTextRowArg>>,
    values: Option<Vec<ParagraphValueArg>>,
    items: Option<Vec<ImageCaptionItemArg>>,
    end_texts: Option<Vec<String>>,
    heading_style: Option<String>,
    para_ids: Option<Vec<String>>,
    address: Option<String>,
    reference: Option<String>,
    categories: Option<Vec<String>>,
    series: Option<Vec<ChartSeriesFillArg>>,
}

impl BatchEditArg {
    fn into_core(self) -> Result<bindings::BatchEdit, JsValue> {
        let decode = |arg: LocatorArg| bindings::decode_locator(&arg.opaque).map_err(binding_error);
        Ok(bindings::BatchEdit {
            operation: self.operation,
            locator: self.locator.map(decode).transpose()?,
            locators: self
                .locators
                .map(|values| values.into_iter().map(decode).collect::<Result<Vec<_>, _>>())
                .transpose()?,
            text: self.text,
            original: self.original,
            author: self.author,
            date: self.date,
            lines: self.lines,
            level: self.level,
            hidden: self.hidden,
            replacement: self.replacement.map(serde_bytes::ByteBuf::into_vec),
            latin: self.latin,
            east_asian: self.east_asian,
            percent: self.percent,
            para_id: self.para_id,
            new_slide_id: self.new_slide_id,
            new_slide_number: self.new_slide_number,
            number: self.number,
            boolean: self.boolean,
            cells: self.cells,
            member_rows: self.member_rows,
            rows: self.rows.map(|rows| rows.into_iter().map(|row| row.cells).collect()),
            values: self.values.map(|values| {
                values
                    .into_iter()
                    .map(|value| bindings::ParagraphValue {
                        para_id: value.para_id,
                        text: value.text,
                    })
                    .collect()
            }),
            items: self.items.map(|items| {
                items
                    .into_iter()
                    .map(|item| bindings::ImageCaptionItem {
                        image: item.image.into_vec(),
                        caption: item.caption,
                    })
                    .collect()
            }),
            end_texts: self.end_texts,
            heading_style: self.heading_style,
            para_ids: self.para_ids,
            address: self.address,
            reference: self.reference,
            categories: self.categories,
            series: self.series.map(|series| {
                series
                    .into_iter()
                    .map(|one| bindings::ChartSeriesFill { name: one.name, values: one.values })
                    .collect()
            }),
        })
    }
}

/// Apply edits in the supplied order. A structural edit must be the final edit:
/// it can invalidate source-order paths, so accepting a later locator would be
/// pretending stale evidence was safe.
#[wasm_bindgen(js_name = applyEdits, unchecked_return_type = "WriteResult")]
pub fn apply_edits(
    bytes: &[u8],
    #[wasm_bindgen(unchecked_param_type = "Array<BatchEdit>")] edits: JsValue,
) -> Result<JsValue, JsValue> {
    let edits: Vec<BatchEditArg> = from_js(edits)?;
    let edits = edits.into_iter().map(BatchEditArg::into_core).collect::<Result<Vec<_>, _>>()?;
    let (bytes, preservation) = bindings::apply_edits(bytes, edits).map_err(binding_error)?;
    to_js(&WriteResult {
        bytes: serde_bytes::ByteBuf::from(bytes),
        preservation: preservation.into_iter().map(Into::into).collect(),
    })
}

// ---------------------------------------------------------------------------
// DOCX creation
// ---------------------------------------------------------------------------

/// One block in a document built from scratch.
#[derive(Deserialize, Default)]
#[serde(rename_all = "camelCase", default)]
struct DocxCreateBlockArg {
    /// paragraph, listItem, heading, table, or styledTable.
    kind: String,
    text: Option<String>,
    level: Option<u32>,
    rows: Option<Vec<Vec<String>>>,
    widths: Option<Vec<u32>>,
    header_fill: Option<String>,
}

/// Blocks plus the core document properties the package records.
#[derive(Deserialize, Default)]
#[serde(rename_all = "camelCase", default)]
struct DocxCreateOptionsArg {
    blocks: Vec<DocxCreateBlockArg>,
    title: String,
    author: String,
    created_at: String,
}

fn create_blocks(
    blocks: Vec<DocxCreateBlockArg>,
) -> Result<Vec<anydoc::office_create::DocxCreateBlock>, JsValue> {
    blocks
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
            kind => Err(invalid(format!("unsupported DOCX create block: {kind}"))),
        })
        .collect()
}

/// Create the DOCX family Glinda builds from scratch.
#[wasm_bindgen(js_name = docxCreate)]
pub fn docx_create(
    #[wasm_bindgen(unchecked_param_type = "Array<DocxCreateBlock>")] blocks: JsValue,
) -> Result<Box<[u8]>, JsValue> {
    let blocks = create_blocks(from_js(blocks)?)?;
    plain(anydoc::office_create::docx_create_with_properties(&blocks, "", "", ""))
}

/// Create a DOCX and record its title, author and creation date.
#[wasm_bindgen(js_name = docxCreateWithProperties)]
pub fn docx_create_with_properties(
    #[wasm_bindgen(unchecked_param_type = "DocxCreateOptions")] options: JsValue,
) -> Result<Box<[u8]>, JsValue> {
    let options: DocxCreateOptionsArg = from_js(options)?;
    let blocks = create_blocks(options.blocks)?;
    plain(anydoc::office_create::docx_create_with_properties(
        &blocks,
        &options.title,
        &options.author,
        &options.created_at,
    ))
}

/// Create a DOCX whose paragraphs retain the page coordinates in Glinda's
/// positioned PDF text dump.
#[wasm_bindgen(js_name = docxCreatePositionedDump)]
pub fn docx_create_positioned_dump(dump: &str) -> Result<Box<[u8]>, JsValue> {
    plain(anydoc::office_create::docx_create_positioned_dump(dump))
}

// ---------------------------------------------------------------------------
// DOCX editing
// ---------------------------------------------------------------------------

/// Validate a DOCX package and return its bytes without reserializing it.
#[wasm_bindgen(js_name = docxNoop)]
pub fn docx_noop(bytes: &[u8]) -> Result<Box<[u8]>, JsValue> {
    plain(anydoc::docx_no_op(bytes))
}

/// Replace the text of one simple DOCX run.
#[wasm_bindgen(js_name = docxReplaceRunText)]
pub fn docx_replace_run_text(
    bytes: &[u8],
    #[wasm_bindgen(unchecked_param_type = "SourceLocator")] locator: JsValue,
    text: &str,
) -> Result<Box<[u8]>, JsValue> {
    plain(anydoc::docx_replace_run_text(bytes, &decode(locator)?, text))
}

/// Replace one DOCX paragraph using canonical run markers.
#[wasm_bindgen(js_name = docxReplaceParagraphMarked)]
pub fn docx_replace_paragraph_marked(
    bytes: &[u8],
    #[wasm_bindgen(unchecked_param_type = "SourceLocator")] locator: JsValue,
    text: &str,
) -> Result<Box<[u8]>, JsValue> {
    plain(anydoc::docx_replace_paragraph_marked(bytes, &decode(locator)?, text))
}

/// Record a native Word deletion and insertion for one exact stretch of text.
#[wasm_bindgen(js_name = docxTrackParagraphReplacement)]
pub fn docx_track_paragraph_replacement(
    bytes: &[u8],
    #[wasm_bindgen(unchecked_param_type = "SourceLocator")] locator: JsValue,
    original: &str,
    replacement: &str,
    author: &str,
    date: &str,
) -> Result<Box<[u8]>, JsValue> {
    plain(anydoc::docx_track_paragraph_replacement(
        bytes,
        &decode(locator)?,
        original,
        replacement,
        author,
        date,
    ))
}

/// Accept all tracked insertions and deletions in the DOCX.
#[wasm_bindgen(js_name = docxAcceptAllTrackedChanges)]
pub fn docx_accept_all_tracked_changes(bytes: &[u8]) -> Result<Box<[u8]>, JsValue> {
    plain(anydoc::docx_accept_all_tracked_changes(bytes))
}

/// Reject all tracked insertions and deletions in the DOCX.
#[wasm_bindgen(js_name = docxRejectAllTrackedChanges)]
pub fn docx_reject_all_tracked_changes(bytes: &[u8]) -> Result<Box<[u8]>, JsValue> {
    plain(anydoc::docx_reject_all_tracked_changes(bytes))
}

/// Delete one DOCX paragraph using reader-produced evidence.
#[wasm_bindgen(js_name = docxDeleteParagraph)]
pub fn docx_delete_paragraph(
    bytes: &[u8],
    #[wasm_bindgen(unchecked_param_type = "SourceLocator")] locator: JsValue,
) -> Result<Box<[u8]>, JsValue> {
    plain(anydoc::docx_delete_paragraph(bytes, &decode(locator)?))
}

/// Delete an addressed heading and its body up to the next same-style heading.
#[wasm_bindgen(js_name = docxDeleteSection)]
pub fn docx_delete_section(
    bytes: &[u8],
    #[wasm_bindgen(unchecked_param_type = "SourceLocator")] locator: JsValue,
    heading_style: &str,
) -> Result<Box<[u8]>, JsValue> {
    plain(anydoc::docx_delete_section(bytes, &decode(locator)?, heading_style))
}

/// Delete an addressed paragraph and its body up to an end text or boundary.
#[wasm_bindgen(js_name = docxDeleteBetween)]
pub fn docx_delete_between(
    bytes: &[u8],
    #[wasm_bindgen(unchecked_param_type = "SourceLocator")] locator: JsValue,
    end_texts: Vec<String>,
    boundary_heading_style: &str,
) -> Result<Box<[u8]>, JsValue> {
    plain(anydoc::docx_delete_between(bytes, &decode(locator)?, &end_texts, boundary_heading_style))
}

/// Change the existing numbering level of one DOCX paragraph.
#[wasm_bindgen(js_name = docxSetParagraphLevel)]
pub fn docx_set_paragraph_level(
    bytes: &[u8],
    #[wasm_bindgen(unchecked_param_type = "SourceLocator")] locator: JsValue,
    level: u32,
) -> Result<Box<[u8]>, JsValue> {
    plain(anydoc::docx_set_paragraph_level(bytes, &decode(locator)?, level))
}

/// Clone an addressed paragraph after itself with a fresh `paraId` and text.
#[wasm_bindgen(js_name = docxInsertParagraphAfter)]
pub fn docx_insert_paragraph_after(
    bytes: &[u8],
    #[wasm_bindgen(unchecked_param_type = "SourceLocator")] locator: JsValue,
    para_id: &str,
    text: &str,
) -> Result<Box<[u8]>, JsValue> {
    plain(anydoc::docx_insert_paragraph_after(bytes, &decode(locator)?, para_id, text))
}

/// Replace the package media bytes behind one DOCX image locator.
#[wasm_bindgen(js_name = docxReplaceImage)]
pub fn docx_replace_image(
    bytes: &[u8],
    #[wasm_bindgen(unchecked_param_type = "SourceLocator")] locator: JsValue,
    replacement: &[u8],
) -> Result<Box<[u8]>, JsValue> {
    plain(anydoc::docx_replace_image(bytes, &decode(locator)?, replacement))
}

/// Fill the first paragraph of addressed row cells.
#[wasm_bindgen(js_name = docxFillTableRowCells)]
pub fn docx_fill_table_row_cells(
    bytes: &[u8],
    #[wasm_bindgen(unchecked_param_type = "SourceLocator")] locator: JsValue,
    #[wasm_bindgen(unchecked_param_type = "Array<string | undefined | null>")] cells: JsValue,
) -> Result<Box<[u8]>, JsValue> {
    let cells: Vec<Option<String>> = from_js(cells)?;
    plain(anydoc::docx_fill_table_row_cells(bytes, &decode(locator)?, &cells))
}

/// Replace a table row group with clones of its first row.
#[wasm_bindgen(js_name = docxExpandTableRowGroup)]
pub fn docx_expand_table_row_group(
    bytes: &[u8],
    #[wasm_bindgen(unchecked_param_type = "SourceLocator")] locator: JsValue,
    member_rows: Vec<u32>,
    #[wasm_bindgen(unchecked_param_type = "Array<OptionalTextRow>")] rows: JsValue,
    para_ids: Vec<String>,
) -> Result<Box<[u8]>, JsValue> {
    let rows: Vec<OptionalTextRowArg> = from_js(rows)?;
    let rows: Vec<Vec<Option<String>>> = rows.into_iter().map(|row| row.cells).collect();
    plain(anydoc::docx_expand_table_row_group(
        bytes,
        &decode(locator)?,
        &member_rows,
        &rows,
        &para_ids,
    ))
}

/// Replace a consecutive paragraph group with clones of its first member.
#[wasm_bindgen(js_name = docxExpandParagraphGroup)]
pub fn docx_expand_paragraph_group(
    bytes: &[u8],
    #[wasm_bindgen(unchecked_param_type = "Array<SourceLocator>")] members: JsValue,
    #[wasm_bindgen(unchecked_param_type = "Array<ParagraphValue>")] values: JsValue,
) -> Result<Box<[u8]>, JsValue> {
    let members = decode_all(members)?;
    let values: Vec<ParagraphValueArg> = from_js(values)?;
    let values: Vec<(String, String)> =
        values.into_iter().map(|value| (value.para_id, value.text)).collect();
    plain(anydoc::docx_expand_paragraph_group(bytes, &members, &values))
}

/// Replace an addressed image-and-caption template with supplied pairs.
#[wasm_bindgen(js_name = docxExpandImageCaptionPairs)]
pub fn docx_expand_image_caption_pairs(
    bytes: &[u8],
    #[wasm_bindgen(unchecked_param_type = "SourceLocator")] caption: JsValue,
    #[wasm_bindgen(unchecked_param_type = "Array<ImageCaptionItem>")] items: JsValue,
    para_ids: Vec<String>,
) -> Result<Box<[u8]>, JsValue> {
    let items: Vec<ImageCaptionItemArg> = from_js(items)?;
    let items: Vec<(Vec<u8>, String)> =
        items.into_iter().map(|item| (item.image.into_vec(), item.caption)).collect();
    plain(anydoc::docx_expand_image_caption_pairs(bytes, &decode(caption)?, &items, &para_ids))
}

/// A rewritten package, whether it changed, and how many images it held.
#[derive(Serialize)]
#[serde(rename_all = "camelCase")]
pub struct DocxImageCountResult {
    pub bytes: serde_bytes::ByteBuf,
    pub changed: bool,
    pub image_count: u32,
}

/// A rewritten package and how many drawings were resized.
#[derive(Serialize)]
#[serde(rename_all = "camelCase")]
pub struct DocxImageFitResult {
    pub bytes: serde_bytes::ByteBuf,
    pub fitted: u32,
}

/// Replace a fragmented image header with a renderer-safe text header.
#[wasm_bindgen(
    js_name = docxNormalizeFragmentedHeader,
    unchecked_return_type = "DocxHeaderNormalizationResult"
)]
pub fn docx_normalize_fragmented_header(bytes: &[u8]) -> Result<JsValue, JsValue> {
    let (bytes, changed, image_count) =
        anydoc::docx_normalize_fragmented_header(bytes).map_err(native_error)?;
    to_js(&DocxImageCountResult {
        bytes: serde_bytes::ByteBuf::from(bytes),
        changed,
        image_count: image_count as u32,
    })
}

/// Split a paragraph of several drawings into one paragraph per drawing.
#[wasm_bindgen(
    js_name = docxSplitImagesIntoPages,
    unchecked_return_type = "DocxImagePaginationResult"
)]
pub fn docx_split_images_into_pages(bytes: &[u8]) -> Result<JsValue, JsValue> {
    let (bytes, changed, image_count) =
        anydoc::docx_split_images_into_pages(bytes).map_err(native_error)?;
    to_js(&DocxImageCountResult {
        bytes: serde_bytes::ByteBuf::from(bytes),
        changed,
        image_count: image_count as u32,
    })
}

/// Resize every PNG-backed drawing to one display width.
#[wasm_bindgen(js_name = docxFitImages, unchecked_return_type = "DocxImageFitResult")]
pub fn docx_fit_images(bytes: &[u8], width_emu: f64) -> Result<JsValue, JsValue> {
    if !(width_emu.is_finite() && width_emu >= 0.0) {
        return Err(invalid("widthEmu must be positive"));
    }
    let (bytes, fitted) = anydoc::docx_fit_images(bytes, width_emu as u64).map_err(native_error)?;
    to_js(&DocxImageFitResult { bytes: serde_bytes::ByteBuf::from(bytes), fitted: fitted as u32 })
}

/// DOCX paragraph, hyperlink, tracked-change, comment and hidden-run counts.
#[derive(Serialize)]
#[serde(rename_all = "camelCase")]
pub struct DocxPackageInspect {
    pub paragraphs: u32,
    pub hyperlinks: u32,
    pub tracked_changes: u32,
    pub comments: u32,
    pub hidden_runs: u32,
}

/// Count DOCX paragraphs, hyperlinks, tracked changes, comments and hidden runs.
#[wasm_bindgen(js_name = docxInspectPackage, unchecked_return_type = "DocxPackageInspect")]
pub fn docx_inspect_package(bytes: &[u8]) -> Result<JsValue, JsValue> {
    let value = anydoc::office_read::docx_inspect_package(bytes).map_err(native_error)?;
    to_js(&DocxPackageInspect {
        paragraphs: value.paragraphs,
        hyperlinks: value.hyperlinks,
        tracked_changes: value.tracked_changes,
        comments: value.comments,
        hidden_runs: value.hidden_runs,
    })
}

// ---------------------------------------------------------------------------
// PPTX
// ---------------------------------------------------------------------------

macro_rules! pptx_locator_write {
    ($(#[$meta:meta])* $rust:ident, $js:literal, $core:path) => {
        $(#[$meta])*
        #[wasm_bindgen(js_name = $js, unchecked_return_type = "WriteResult")]
        pub fn $rust(
            bytes: &[u8],
            #[wasm_bindgen(unchecked_param_type = "SourceLocator")] locator: JsValue,
        ) -> Result<JsValue, JsValue> {
            written($core(bytes, &decode(locator)?).map_err(native_error)?)
        }
    };
}

/// Validate a PPTX package and return its bytes without reserializing it.
#[wasm_bindgen(js_name = pptxNoop, unchecked_return_type = "WriteResult")]
pub fn pptx_noop(bytes: &[u8]) -> Result<JsValue, JsValue> {
    written(anydoc::presentation::pptx_noop(bytes).map_err(native_error)?)
}

pptx_locator_write!(
    /// Turn on shrink-to-fit autofit for the addressed text body.
    pptx_set_text_autofit,
    "pptxSetTextAutofit",
    anydoc::presentation::pptx_set_text_autofit
);
pptx_locator_write!(
    /// Delete the addressed shape.
    pptx_delete_shape,
    "pptxDeleteShape",
    anydoc::presentation::pptx_delete_shape
);
pptx_locator_write!(
    /// Remove explicit character spacing from the addressed text.
    pptx_clear_character_spacing,
    "pptxClearCharacterSpacing",
    anydoc::presentation::pptx_clear_character_spacing
);
pptx_locator_write!(
    /// Remove the addressed slide.
    pptx_remove_slide,
    "pptxRemoveSlide",
    anydoc::presentation::pptx_remove_slide
);

/// Replace the text of the addressed paragraph.
#[wasm_bindgen(js_name = pptxReplaceParagraphText, unchecked_return_type = "WriteResult")]
pub fn pptx_replace_paragraph_text(
    bytes: &[u8],
    #[wasm_bindgen(unchecked_param_type = "SourceLocator")] locator: JsValue,
    text: &str,
) -> Result<JsValue, JsValue> {
    written(
        anydoc::presentation::pptx_replace_paragraph_text(bytes, &decode(locator)?, text)
            .map_err(native_error)?,
    )
}

/// Replace the addressed text body with one paragraph per line.
#[wasm_bindgen(js_name = pptxReplaceText, unchecked_return_type = "WriteResult")]
pub fn pptx_replace_text(
    bytes: &[u8],
    #[wasm_bindgen(unchecked_param_type = "SourceLocator")] locator: JsValue,
    lines: Vec<String>,
) -> Result<JsValue, JsValue> {
    written(
        anydoc::presentation::pptx_replace_text(bytes, &decode(locator)?, &lines)
            .map_err(native_error)?,
    )
}

/// Change the outline level of the addressed paragraph.
#[wasm_bindgen(js_name = pptxSetParagraphLevel, unchecked_return_type = "WriteResult")]
pub fn pptx_set_paragraph_level(
    bytes: &[u8],
    #[wasm_bindgen(unchecked_param_type = "SourceLocator")] locator: JsValue,
    level: u32,
) -> Result<JsValue, JsValue> {
    written(
        anydoc::presentation::pptx_set_paragraph_level(bytes, &decode(locator)?, level)
            .map_err(native_error)?,
    )
}

/// Replace the media bytes behind the addressed picture.
#[wasm_bindgen(js_name = pptxReplaceImage, unchecked_return_type = "WriteResult")]
pub fn pptx_replace_image(
    bytes: &[u8],
    #[wasm_bindgen(unchecked_param_type = "SourceLocator")] locator: JsValue,
    replacement: &[u8],
) -> Result<JsValue, JsValue> {
    written(
        anydoc::presentation::pptx_replace_image(bytes, &decode(locator)?, replacement)
            .map_err(native_error)?,
    )
}

/// Replace the addressed slide's speaker notes.
#[wasm_bindgen(js_name = pptxSetNotes, unchecked_return_type = "WriteResult")]
pub fn pptx_set_notes(
    bytes: &[u8],
    #[wasm_bindgen(unchecked_param_type = "SourceLocator")] locator: JsValue,
    lines: Vec<String>,
) -> Result<JsValue, JsValue> {
    written(
        anydoc::presentation::pptx_set_notes(bytes, &decode(locator)?, &lines)
            .map_err(native_error)?,
    )
}

/// Show or hide the addressed slide.
#[wasm_bindgen(js_name = pptxSetSlideHidden, unchecked_return_type = "WriteResult")]
pub fn pptx_set_slide_hidden(
    bytes: &[u8],
    #[wasm_bindgen(unchecked_param_type = "SourceLocator")] locator: JsValue,
    hidden: bool,
) -> Result<JsValue, JsValue> {
    written(
        anydoc::presentation::pptx_set_slide_hidden(bytes, &decode(locator)?, hidden)
            .map_err(native_error)?,
    )
}

/// Show or hide the addressed shape.
#[wasm_bindgen(js_name = pptxSetShapeHidden, unchecked_return_type = "WriteResult")]
pub fn pptx_set_shape_hidden(
    bytes: &[u8],
    #[wasm_bindgen(unchecked_param_type = "SourceLocator")] locator: JsValue,
    hidden: bool,
) -> Result<JsValue, JsValue> {
    written(
        anydoc::presentation::pptx_set_shape_hidden(bytes, &decode(locator)?, hidden)
            .map_err(native_error)?,
    )
}

/// Set the Latin and East Asian typefaces of the addressed text.
#[wasm_bindgen(js_name = pptxSetFonts, unchecked_return_type = "WriteResult")]
pub fn pptx_set_fonts(
    bytes: &[u8],
    #[wasm_bindgen(unchecked_param_type = "SourceLocator")] locator: JsValue,
    latin: Option<String>,
    east_asian: Option<String>,
) -> Result<JsValue, JsValue> {
    written(
        anydoc::presentation::pptx_set_fonts(
            bytes,
            &decode(locator)?,
            latin.as_deref(),
            east_asian.as_deref(),
        )
        .map_err(native_error)?,
    )
}

/// Grow the addressed shape's geometry by a percentage.
#[wasm_bindgen(js_name = pptxExpandShapeGeometry, unchecked_return_type = "WriteResult")]
pub fn pptx_expand_shape_geometry(
    bytes: &[u8],
    #[wasm_bindgen(unchecked_param_type = "SourceLocator")] locator: JsValue,
    percent: f64,
) -> Result<JsValue, JsValue> {
    written(
        anydoc::presentation::pptx_expand_shape_geometry(bytes, &decode(locator)?, percent)
            .map_err(native_error)?,
    )
}

/// Set the addressed shape's position and size in EMU.
#[wasm_bindgen(js_name = pptxSetShapeGeometry, unchecked_return_type = "WriteResult")]
pub fn pptx_set_shape_geometry(
    bytes: &[u8],
    #[wasm_bindgen(unchecked_param_type = "SourceLocator")] locator: JsValue,
    x: f64,
    y: f64,
    width: f64,
    height: f64,
) -> Result<JsValue, JsValue> {
    if !(width.is_finite() && width >= 0.0) {
        return Err(invalid("width must be positive"));
    }
    if !(height.is_finite() && height >= 0.0) {
        return Err(invalid("height must be positive"));
    }
    written(
        anydoc::presentation::pptx_set_shape_geometry(
            bytes,
            &decode(locator)?,
            x as i64,
            y as i64,
            width as u64,
            height as u64,
        )
        .map_err(native_error)?,
    )
}

/// Edit one chart-data cell in an XLSX workbook embedded in a PPTX.
#[wasm_bindgen(js_name = pptxSetEmbeddedChartCell, unchecked_return_type = "WriteResult")]
pub fn pptx_set_embedded_chart_cell(
    bytes: &[u8],
    #[wasm_bindgen(unchecked_param_type = "SourceLocator")] embedded: JsValue,
    sheet_name: &str,
    address: &str,
    value: String,
) -> Result<JsValue, JsValue> {
    written(
        anydoc::spreadsheet::pptx_edit_embedded_xlsx_cell_at(
            bytes,
            &decode(embedded)?,
            sheet_name,
            address,
            anydoc::spreadsheet::XlsxCellEdit::SetValue(anydoc::spreadsheet::XlsxValue::String(
                value,
            )),
        )
        .map_err(native_error)?,
    )
}

/// One addressable string in chart rich text or a string cache.
#[derive(Serialize)]
#[serde(rename_all = "camelCase")]
pub struct PptxChartText {
    pub locator: SourceLocator,
    pub kind: String,
    pub value: String,
}

/// Read addressable strings from chart rich text and string caches.
#[wasm_bindgen(js_name = pptxChartText, unchecked_return_type = "Array<PptxChartText>")]
pub fn pptx_chart_text(bytes: &[u8]) -> Result<JsValue, JsValue> {
    let items = anydoc::presentation::pptx_chart_text(bytes).map_err(native_error)?;
    let items: Vec<PptxChartText> = items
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
        .collect();
    to_js(&items)
}

/// Replace one addressable chart string.
#[wasm_bindgen(js_name = pptxReplaceChartText, unchecked_return_type = "WriteResult")]
pub fn pptx_replace_chart_text(
    bytes: &[u8],
    #[wasm_bindgen(unchecked_param_type = "SourceLocator")] locator: JsValue,
    value: &str,
) -> Result<JsValue, JsValue> {
    written(
        anydoc::presentation::pptx_replace_chart_text(bytes, &decode(locator)?, value)
            .map_err(native_error)?,
    )
}

/// Fill categories and series of an existing editable chart.
#[wasm_bindgen(js_name = pptxFillChart, unchecked_return_type = "WriteResult")]
pub fn pptx_fill_chart(
    bytes: &[u8],
    #[wasm_bindgen(unchecked_param_type = "SourceLocator")] locator: JsValue,
    categories: Vec<String>,
    #[wasm_bindgen(unchecked_param_type = "Array<PptxChartSeriesFill>")] series: JsValue,
) -> Result<JsValue, JsValue> {
    let series: Vec<ChartSeriesFillArg> = from_js(series)?;
    let series: Vec<_> = series
        .into_iter()
        .map(|one| anydoc::presentation::PptxChartSeriesFill { name: one.name, values: one.values })
        .collect();
    written(
        anydoc::presentation::pptx_fill_chart(bytes, &decode(locator)?, &categories, &series)
            .map_err(native_error)?,
    )
}

/// Create an empty one-slide presentation.
#[wasm_bindgen(js_name = pptxCreateBlank)]
pub fn pptx_create_blank() -> Result<Box<[u8]>, JsValue> {
    plain(anydoc::office_create::pptx_create_blank())
}

/// Create one full-slide PNG picture per input image.
#[wasm_bindgen(js_name = pptxCreateImageDeck)]
pub fn pptx_create_image_deck(
    #[wasm_bindgen(unchecked_param_type = "Array<Uint8Array>")] png_slides: JsValue,
    width_emu: f64,
    height_emu: f64,
) -> Result<Box<[u8]>, JsValue> {
    if !(width_emu.is_finite() && width_emu >= 0.0) {
        return Err(invalid("width must be positive"));
    }
    if !(height_emu.is_finite() && height_emu >= 0.0) {
        return Err(invalid("height must be positive"));
    }
    let slides: Vec<serde_bytes::ByteBuf> = from_js(png_slides)?;
    let slides: Vec<Vec<u8>> = slides.into_iter().map(serde_bytes::ByteBuf::into_vec).collect();
    plain(anydoc::office_create::pptx_create_image_deck(
        &slides,
        width_emu as u64,
        height_emu as u64,
    ))
}

/// Move a slide from one one-based position to another.
#[wasm_bindgen(js_name = pptxReorderSlide, unchecked_return_type = "WriteResult")]
pub fn pptx_reorder_slide(
    bytes: &[u8],
    from_position: u32,
    to_position: u32,
) -> Result<JsValue, JsValue> {
    written(
        anydoc::presentation::pptx_reorder_slide(
            bytes,
            from_position as usize,
            to_position as usize,
        )
        .map_err(native_error)?,
    )
}

/// Copy one slide out of another presentation into this one.
#[wasm_bindgen(js_name = pptxImportSlide, unchecked_return_type = "WriteResult")]
pub fn pptx_import_slide(
    bytes: &[u8],
    source_bytes: &[u8],
    #[wasm_bindgen(unchecked_param_type = "SourceLocator")] source_slide: JsValue,
) -> Result<JsValue, JsValue> {
    written(
        anydoc::presentation::pptx_import_slide(bytes, source_bytes, &decode(source_slide)?)
            .map_err(native_error)?,
    )
}

/// Remove PowerPoint revision-tracking identifiers from the package.
#[wasm_bindgen(js_name = pptxStripRevisionTracking, unchecked_return_type = "WriteResult")]
pub fn pptx_strip_revision_tracking(bytes: &[u8]) -> Result<JsValue, JsValue> {
    written(anydoc::presentation::pptx_strip_revision_tracking(bytes).map_err(native_error)?)
}

/// Renumber slide parts so their names run consecutively.
#[wasm_bindgen(js_name = pptxCompactSlidePartNames, unchecked_return_type = "WriteResult")]
pub fn pptx_compact_slide_part_names(bytes: &[u8]) -> Result<JsValue, JsValue> {
    written(anydoc::presentation::pptx_compact_slide_part_names(bytes).map_err(native_error)?)
}

/// Duplicate the addressed slide at a new one-based position.
#[wasm_bindgen(js_name = pptxDuplicateSlide, unchecked_return_type = "WriteResult")]
pub fn pptx_duplicate_slide(
    bytes: &[u8],
    #[wasm_bindgen(unchecked_param_type = "SourceLocator")] locator: JsValue,
    new_slide_id: &str,
    new_slide_number: u32,
) -> Result<JsValue, JsValue> {
    written(
        anydoc::presentation::pptx_duplicate_slide(
            bytes,
            &decode(locator)?,
            new_slide_id,
            new_slide_number,
        )
        .map_err(native_error)?,
    )
}

/// Per-slide production measurements.
#[derive(Serialize)]
#[serde(rename_all = "camelCase")]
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

/// Deck-level production measurements.
#[derive(Serialize)]
#[serde(rename_all = "camelCase")]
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

/// Compute the typed PowerPoint production measurements Glinda consumes.
#[wasm_bindgen(
    js_name = pptxProductionMetrics,
    unchecked_return_type = "PptxProductionMetrics"
)]
pub fn pptx_production_metrics(bytes: &[u8], file_name: &str) -> Result<JsValue, JsValue> {
    let value = anydoc::presentation_analysis::pptx_production_metrics(bytes, file_name)
        .map_err(native_error)?;
    to_js(&PptxProductionMetrics {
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

/// One theme colour.
#[derive(Serialize)]
#[serde(rename_all = "camelCase")]
pub struct PptxThemeColor {
    pub name: String,
    pub value: String,
}

/// One slide's background and fonts.
#[derive(Serialize)]
#[serde(rename_all = "camelCase")]
pub struct PptxSlideDesign {
    pub slide_number: u32,
    pub locator: SourceLocator,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub background: Option<String>,
    pub fonts: Vec<String>,
}

/// Theme colours, fonts and per-slide design facts.
#[derive(Serialize)]
#[serde(rename_all = "camelCase")]
pub struct PptxDesignFacts {
    pub theme_colors: Vec<PptxThemeColor>,
    pub fonts: Vec<String>,
    pub slides: Vec<PptxSlideDesign>,
}

/// Inspect theme colours, slide backgrounds and fonts as typed facts.
#[wasm_bindgen(js_name = pptxInspectDesign, unchecked_return_type = "PptxDesignFacts")]
pub fn pptx_inspect_design(bytes: &[u8]) -> Result<JsValue, JsValue> {
    let value = anydoc::presentation_analysis::pptx_inspect_design(bytes).map_err(native_error)?;
    to_js(&PptxDesignFacts {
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

/// One slide's comparable content fingerprint.
#[derive(Serialize)]
#[serde(rename_all = "camelCase")]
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

/// One difference between two versions of a slide.
#[derive(Serialize)]
#[serde(rename_all = "camelCase")]
pub struct PptxSlideChange {
    pub kind: String,
    pub label: String,
    pub original: String,
    pub revised: String,
}

/// One slide's comparison verdict.
#[derive(Serialize)]
#[serde(rename_all = "camelCase")]
pub struct PptxSlideDiff {
    pub slide_number: u32,
    pub status: String,
    pub changes: Vec<PptxSlideChange>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub original: Option<PptxSlideSnapshot>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub revised: Option<PptxSlideSnapshot>,
}

/// Slide-level evidence for two compared decks.
#[derive(Serialize)]
#[serde(rename_all = "camelCase")]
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

/// Compare 2 PowerPoint byte streams and return typed slide-level evidence.
#[wasm_bindgen(js_name = pptxCompare, unchecked_return_type = "PptxComparison")]
pub fn pptx_compare(
    original: &[u8],
    revised: &[u8],
    original_file_name: &str,
    revised_file_name: &str,
) -> Result<JsValue, JsValue> {
    let value = anydoc::presentation_analysis::pptx_compare(
        original,
        revised,
        original_file_name,
        revised_file_name,
    )
    .map_err(native_error)?;
    to_js(&PptxComparison {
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

// ---------------------------------------------------------------------------
// XLSX
// ---------------------------------------------------------------------------

/// One cell in a workbook built from scratch.
#[derive(Deserialize, Default)]
#[serde(rename_all = "camelCase", default)]
struct XlsxBuildCellArg {
    text: Option<String>,
    number: Option<f64>,
    boolean: Option<bool>,
    formula: Option<String>,
    style_index: Option<u32>,
}

/// One row in a workbook built from scratch.
#[derive(Deserialize, Default)]
#[serde(rename_all = "camelCase", default)]
struct XlsxBuildRowArg {
    cells: Vec<XlsxBuildCellArg>,
}

/// One reusable cell style in a workbook built from scratch.
#[derive(Deserialize, Default)]
#[serde(rename_all = "camelCase", default)]
struct XlsxBuildStyleArg {
    bold: Option<bool>,
    font_color: Option<String>,
    fill_color: Option<String>,
    wrap_text: Option<bool>,
    horizontal_alignment: Option<String>,
    vertical_alignment: Option<String>,
    number_format: Option<String>,
}

/// One data-validation rule.
#[derive(Deserialize, Default)]
#[serde(rename_all = "camelCase", default)]
struct XlsxBuildValidationArg {
    sqref: String,
    formula: String,
}

/// One sheet in a workbook built from scratch.
#[derive(Deserialize, Default)]
#[serde(rename_all = "camelCase", default)]
struct XlsxBuildSheetArg {
    name: String,
    rows: Vec<XlsxBuildRowArg>,
    column_widths: Option<Vec<f64>>,
    row_heights: Option<Vec<f64>>,
    auto_filter: Option<String>,
    visibility: Option<String>,
    protected: Option<bool>,
    frozen_rows: Option<u32>,
    validations: Option<Vec<XlsxBuildValidationArg>>,
}

/// A whole workbook built from scratch.
#[derive(Deserialize, Default)]
#[serde(rename_all = "camelCase", default)]
struct XlsxBuildWorkbookArg {
    sheets: Vec<XlsxBuildSheetArg>,
    styles: Option<Vec<XlsxBuildStyleArg>>,
}

fn build_cell(cell: XlsxBuildCellArg) -> Result<anydoc::spreadsheet::XlsxBuildCell, JsValue> {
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
        return Err(invalid("generated XLSX cell accepts one scalar value"));
    }
    Ok(anydoc::spreadsheet::XlsxBuildCell {
        value: values.pop(),
        formula: cell.formula,
        style: cell.style_index,
    })
}

/// Build a whole workbook from scratch.
#[wasm_bindgen(js_name = xlsxBuild)]
pub fn xlsx_build(
    #[wasm_bindgen(unchecked_param_type = "XlsxBuildWorkbook")] spec: JsValue,
) -> Result<Box<[u8]>, JsValue> {
    let spec: XlsxBuildWorkbookArg = from_js(spec)?;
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
                    .collect::<Result<_, JsValue>>()?,
                column_widths: sheet.column_widths.unwrap_or_default(),
                row_heights: sheet.row_heights.unwrap_or_default(),
                auto_filter: sheet.auto_filter,
                visibility: bindings::sheet_visibility_from_name(sheet.visibility.as_deref())
                    .map_err(binding_error)?,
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
        .collect::<Result<_, JsValue>>()?;
    plain(anydoc::spreadsheet::xlsx_build(&anydoc::spreadsheet::XlsxBuildWorkbook {
        sheets,
        styles,
    }))
}

/// Validate an XLSX package and return its bytes without reserializing it.
#[wasm_bindgen(js_name = xlsxNoop, unchecked_return_type = "WriteResult")]
pub fn xlsx_noop(bytes: &[u8]) -> Result<JsValue, JsValue> {
    written(anydoc::spreadsheet::xlsx_noop(bytes).map_err(native_error)?)
}

fn edit_cell(
    bytes: &[u8],
    target: JsValue,
    edit: anydoc::spreadsheet::XlsxCellEdit,
) -> Result<JsValue, JsValue> {
    written(
        anydoc::spreadsheet::xlsx_edit_cell(bytes, &decode(target)?, edit).map_err(native_error)?,
    )
}

/// Set one cell to a string value.
#[wasm_bindgen(js_name = xlsxSetString, unchecked_return_type = "WriteResult")]
pub fn xlsx_set_string(
    bytes: &[u8],
    #[wasm_bindgen(unchecked_param_type = "SourceLocator")] locator: JsValue,
    value: String,
) -> Result<JsValue, JsValue> {
    edit_cell(
        bytes,
        locator,
        anydoc::spreadsheet::XlsxCellEdit::SetValue(anydoc::spreadsheet::XlsxValue::String(value)),
    )
}

/// Set one cell to a number.
#[wasm_bindgen(js_name = xlsxSetNumber, unchecked_return_type = "WriteResult")]
pub fn xlsx_set_number(
    bytes: &[u8],
    #[wasm_bindgen(unchecked_param_type = "SourceLocator")] locator: JsValue,
    value: f64,
) -> Result<JsValue, JsValue> {
    edit_cell(
        bytes,
        locator,
        anydoc::spreadsheet::XlsxCellEdit::SetValue(anydoc::spreadsheet::XlsxValue::Number(value)),
    )
}

/// Set one cell to a boolean.
#[wasm_bindgen(js_name = xlsxSetBoolean, unchecked_return_type = "WriteResult")]
pub fn xlsx_set_boolean(
    bytes: &[u8],
    #[wasm_bindgen(unchecked_param_type = "SourceLocator")] locator: JsValue,
    value: bool,
) -> Result<JsValue, JsValue> {
    edit_cell(
        bytes,
        locator,
        anydoc::spreadsheet::XlsxCellEdit::SetValue(anydoc::spreadsheet::XlsxValue::Boolean(value)),
    )
}

/// One inline rich-text run.
#[derive(Deserialize, Default)]
#[serde(rename_all = "camelCase", default)]
struct XlsxRichTextRunArg {
    text: String,
    font_color: Option<String>,
}

/// Set one cell to inline rich text.
#[wasm_bindgen(js_name = xlsxSetRichText, unchecked_return_type = "WriteResult")]
pub fn xlsx_set_rich_text(
    bytes: &[u8],
    #[wasm_bindgen(unchecked_param_type = "SourceLocator")] locator: JsValue,
    #[wasm_bindgen(unchecked_param_type = "Array<XlsxRichTextRun>")] runs: JsValue,
) -> Result<JsValue, JsValue> {
    let runs: Vec<XlsxRichTextRunArg> = from_js(runs)?;
    let runs = runs
        .into_iter()
        .map(|run| anydoc::spreadsheet::XlsxRichTextRun {
            text: run.text,
            font_color: run.font_color,
        })
        .collect();
    edit_cell(
        bytes,
        locator,
        anydoc::spreadsheet::XlsxCellEdit::SetValue(anydoc::spreadsheet::XlsxValue::RichText(runs)),
    )
}

/// Set one cell's formula and remove its stale cached result.
#[wasm_bindgen(js_name = xlsxSetFormula, unchecked_return_type = "WriteResult")]
pub fn xlsx_set_formula(
    bytes: &[u8],
    #[wasm_bindgen(unchecked_param_type = "SourceLocator")] locator: JsValue,
    formula: String,
) -> Result<JsValue, JsValue> {
    edit_cell(bytes, locator, anydoc::spreadsheet::XlsxCellEdit::SetFormula(formula))
}

/// Clear one cell's value and formula, keeping its style and address.
#[wasm_bindgen(js_name = xlsxClear, unchecked_return_type = "WriteResult")]
pub fn xlsx_clear(
    bytes: &[u8],
    #[wasm_bindgen(unchecked_param_type = "SourceLocator")] locator: JsValue,
) -> Result<JsValue, JsValue> {
    edit_cell(bytes, locator, anydoc::spreadsheet::XlsxCellEdit::Clear)
}

/// Set a string at an address on the addressed sheet, creating the cell.
#[wasm_bindgen(js_name = xlsxSetStringAt, unchecked_return_type = "WriteResult")]
pub fn xlsx_set_string_at(
    bytes: &[u8],
    #[wasm_bindgen(unchecked_param_type = "SourceLocator")] sheet: JsValue,
    address: &str,
    value: String,
) -> Result<JsValue, JsValue> {
    written(
        anydoc::spreadsheet::xlsx_edit_cell_at(
            bytes,
            &decode(sheet)?,
            address,
            anydoc::spreadsheet::XlsxCellEdit::SetValue(anydoc::spreadsheet::XlsxValue::String(
                value,
            )),
        )
        .map_err(native_error)?,
    )
}

/// Change one table's reference range.
#[wasm_bindgen(js_name = xlsxResizeTable, unchecked_return_type = "WriteResult")]
pub fn xlsx_resize_table(
    bytes: &[u8],
    #[wasm_bindgen(unchecked_param_type = "SourceLocator")] table: JsValue,
    reference: &str,
) -> Result<JsValue, JsValue> {
    written(
        anydoc::spreadsheet::xlsx_resize_table(bytes, &decode(table)?, reference)
            .map_err(native_error)?,
    )
}

/// Grow a table to hold `rowCount` data rows, cloning a template row.
#[wasm_bindgen(js_name = xlsxEnsureTableRows, unchecked_return_type = "WriteResult")]
pub fn xlsx_ensure_table_rows(
    bytes: &[u8],
    #[wasm_bindgen(unchecked_param_type = "SourceLocator")] sheet: JsValue,
    #[wasm_bindgen(unchecked_param_type = "SourceLocator")] table: JsValue,
    template_row: u32,
    row_count: u32,
) -> Result<JsValue, JsValue> {
    written(
        anydoc::spreadsheet::xlsx_ensure_table_rows(
            bytes,
            &decode(sheet)?,
            &decode(table)?,
            template_row,
            row_count,
        )
        .map_err(native_error)?,
    )
}

/// Rename the addressed worksheet.
#[wasm_bindgen(js_name = xlsxRenameSheet, unchecked_return_type = "WriteResult")]
pub fn xlsx_rename_sheet(
    bytes: &[u8],
    #[wasm_bindgen(unchecked_param_type = "SourceLocator")] sheet: JsValue,
    new_name: &str,
) -> Result<JsValue, JsValue> {
    written(
        anydoc::spreadsheet::xlsx_rename_sheet(bytes, &decode(sheet)?, new_name)
            .map_err(native_error)?,
    )
}

/// Set the addressed worksheet's visibility.
#[wasm_bindgen(js_name = xlsxSetSheetVisibility, unchecked_return_type = "WriteResult")]
pub fn xlsx_set_sheet_visibility(
    bytes: &[u8],
    #[wasm_bindgen(unchecked_param_type = "SourceLocator")] sheet: JsValue,
    visibility: String,
) -> Result<JsValue, JsValue> {
    let visibility =
        bindings::sheet_visibility_from_name(Some(&visibility)).map_err(binding_error)?;
    written(
        anydoc::spreadsheet::xlsx_set_sheet_visibility(bytes, &decode(sheet)?, visibility)
            .map_err(native_error)?,
    )
}

/// Add an empty worksheet to the workbook.
#[wasm_bindgen(js_name = xlsxAddSheet, unchecked_return_type = "WriteResult")]
pub fn xlsx_add_sheet(
    bytes: &[u8],
    #[wasm_bindgen(unchecked_param_type = "SourceLocator")] workbook: JsValue,
    name: &str,
) -> Result<JsValue, JsValue> {
    written(
        anydoc::spreadsheet::xlsx_add_sheet(bytes, &decode(workbook)?, name)
            .map_err(native_error)?,
    )
}

/// Set a solid fill and wrapping on one cell, creating it if needed.
#[wasm_bindgen(js_name = xlsxStyleCellAt, unchecked_return_type = "WriteResult")]
pub fn xlsx_style_cell_at(
    bytes: &[u8],
    #[wasm_bindgen(unchecked_param_type = "SourceLocator")] sheet: JsValue,
    address: &str,
    fill_color: Option<String>,
    wrap_text: bool,
) -> Result<JsValue, JsValue> {
    written(
        anydoc::spreadsheet::xlsx_style_cell_at(
            bytes,
            &decode(sheet)?,
            address,
            fill_color.as_deref(),
            wrap_text,
        )
        .map_err(native_error)?,
    )
}

/// Set one column's width in Excel character units.
#[wasm_bindgen(js_name = xlsxSetColumnWidth, unchecked_return_type = "WriteResult")]
pub fn xlsx_set_column_width(
    bytes: &[u8],
    #[wasm_bindgen(unchecked_param_type = "SourceLocator")] sheet: JsValue,
    column: u32,
    width: f64,
) -> Result<JsValue, JsValue> {
    written(
        anydoc::spreadsheet::xlsx_set_column_width(bytes, &decode(sheet)?, column, width)
            .map_err(native_error)?,
    )
}

/// One cell edit in a batch.
#[derive(Deserialize, Default)]
#[serde(rename_all = "camelCase", default)]
struct XlsxBatchCellEditArg {
    sheet: Option<LocatorArg>,
    address: String,
    text: Option<String>,
    formula: Option<String>,
    clear: Option<bool>,
    fill_color: Option<String>,
    wrap_text: Option<bool>,
}

/// One column width in a batch.
#[derive(Deserialize, Default)]
#[serde(rename_all = "camelCase", default)]
struct XlsxBatchColumnWidthArg {
    sheet: Option<LocatorArg>,
    column: u32,
    width: f64,
}

fn batch_sheet(sheet: Option<LocatorArg>) -> Result<model::SourceLocator, JsValue> {
    let sheet = sheet.ok_or_else(|| invalid("batch edit requires sheet"))?;
    bindings::decode_locator(&sheet.opaque).map_err(binding_error)
}

/// Apply many cell and width edits while crossing the archive once.
#[wasm_bindgen(js_name = xlsxBatchEdit, unchecked_return_type = "WriteResult")]
pub fn xlsx_batch_edit(
    bytes: &[u8],
    #[wasm_bindgen(unchecked_param_type = "Array<XlsxBatchCellEdit>")] cell_edits: JsValue,
    #[wasm_bindgen(unchecked_param_type = "Array<XlsxBatchColumnWidth>")] column_widths: JsValue,
) -> Result<JsValue, JsValue> {
    let cell_edits: Vec<XlsxBatchCellEditArg> = from_js(cell_edits)?;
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
                sheet: batch_sheet(item.sheet)?,
                address: item.address,
                edit,
                fill_color: item.fill_color,
                wrap_text: item.wrap_text.unwrap_or(false),
            })
        })
        .collect::<Result<Vec<_>, JsValue>>()?;
    let column_widths: Vec<XlsxBatchColumnWidthArg> = from_js(column_widths)?;
    let column_widths = column_widths
        .into_iter()
        .map(|item| {
            Ok(anydoc::spreadsheet::XlsxBatchColumnWidth {
                sheet: batch_sheet(item.sheet)?,
                column: item.column,
                width: item.width,
            })
        })
        .collect::<Result<Vec<_>, JsValue>>()?;
    written(
        anydoc::spreadsheet::xlsx_batch_edit(bytes, &cell_edits, &column_widths)
            .map_err(native_error)?,
    )
}

/// One worksheet image placed with Excel's two-cell drawing anchor.
#[derive(Deserialize, Default)]
#[serde(rename_all = "camelCase", default)]
struct XlsxImagePlacementArg {
    row_index: u32,
    column_index: u32,
    bytes: serde_bytes::ByteBuf,
    extension: String,
}

/// Place images on the addressed worksheet.
#[wasm_bindgen(js_name = xlsxSetSheetImages, unchecked_return_type = "WriteResult")]
pub fn xlsx_set_sheet_images(
    bytes: &[u8],
    #[wasm_bindgen(unchecked_param_type = "SourceLocator")] sheet: JsValue,
    #[wasm_bindgen(unchecked_param_type = "Array<XlsxImagePlacement>")] placements: JsValue,
) -> Result<JsValue, JsValue> {
    let placements: Vec<XlsxImagePlacementArg> = from_js(placements)?;
    let placements: Vec<_> = placements
        .into_iter()
        .map(|placement| anydoc::spreadsheet::XlsxImagePlacement {
            row_index: placement.row_index,
            column_index: placement.column_index,
            bytes: placement.bytes.into_vec(),
            extension: placement.extension,
        })
        .collect();
    written(
        anydoc::spreadsheet::xlsx_set_sheet_images(bytes, &decode(sheet)?, &placements)
            .map_err(native_error)?,
    )
}

/// The parts, drawings and controls an XLSX package carries.
#[derive(Serialize)]
#[serde(rename_all = "camelCase")]
pub struct XlsxPackageEvidence {
    pub parts: Vec<String>,
    pub drawings: Vec<String>,
    pub vml_drawings: Vec<String>,
    pub control_properties: Vec<String>,
    pub table_refs: Vec<String>,
}

/// List the parts, drawings and controls an XLSX package carries.
#[wasm_bindgen(js_name = xlsxPackageEvidence, unchecked_return_type = "XlsxPackageEvidence")]
pub fn xlsx_package_evidence(bytes: &[u8]) -> Result<JsValue, JsValue> {
    let value = anydoc::spreadsheet::xlsx_package_evidence(bytes).map_err(native_error)?;
    to_js(&XlsxPackageEvidence {
        parts: value.parts,
        drawings: value.drawings,
        vml_drawings: value.vml_drawings,
        control_properties: value.control_properties,
        table_refs: value.table_refs,
    })
}

/// One worksheet's protection, validation and visibility constraints.
#[derive(Serialize)]
#[serde(rename_all = "camelCase")]
pub struct XlsxSheetConstraints {
    pub sheet_name: String,
    pub protected: bool,
    pub data_validation_count: u32,
    pub hidden_state: String,
}

/// Every worksheet's constraints.
#[derive(Serialize)]
#[serde(rename_all = "camelCase")]
pub struct XlsxWorkbookConstraints {
    pub sheets: Vec<XlsxSheetConstraints>,
}

/// Read every worksheet's protection, validation and visibility constraints.
#[wasm_bindgen(
    js_name = xlsxInspectWorkbookConstraints,
    unchecked_return_type = "XlsxWorkbookConstraints"
)]
pub fn xlsx_inspect_workbook_constraints(bytes: &[u8]) -> Result<JsValue, JsValue> {
    let value =
        anydoc::spreadsheet::xlsx_inspect_workbook_constraints(bytes).map_err(native_error)?;
    to_js(&XlsxWorkbookConstraints {
        sheets: value
            .sheets
            .into_iter()
            .map(|sheet| XlsxSheetConstraints {
                sheet_name: sheet.name,
                protected: sheet.protected,
                data_validation_count: sheet.data_validation_count,
                hidden_state: bindings::sheet_visibility_name(sheet.visibility).into(),
            })
            .collect(),
    })
}

/// Part-by-part verdict comparing an input package with an output package.
#[derive(Serialize)]
#[serde(rename_all = "camelCase")]
pub struct XlsxPackageComparison {
    pub passed: bool,
    pub compared_part_count: u32,
    pub mismatched_parts: Vec<String>,
    pub missing_parts: Vec<String>,
    pub extra_parts: Vec<String>,
}

impl From<anydoc::spreadsheet::XlsxPackageComparison> for XlsxPackageComparison {
    fn from(value: anydoc::spreadsheet::XlsxPackageComparison) -> Self {
        Self {
            passed: value.passed,
            compared_part_count: value.compared_part_count,
            mismatched_parts: value.mismatched_parts,
            missing_parts: value.missing_parts,
            extra_parts: value.extra_parts,
        }
    }
}

/// Compare two XLSX packages, allowing the named parts to differ.
#[wasm_bindgen(js_name = xlsxComparePackages, unchecked_return_type = "XlsxPackageComparison")]
pub fn xlsx_compare_packages(
    source: &[u8],
    output: &[u8],
    mutable_parts: Vec<String>,
) -> Result<JsValue, JsValue> {
    let value = anydoc::spreadsheet::xlsx_compare_packages(source, output, &mutable_parts)
        .map_err(native_error)?;
    to_js(&XlsxPackageComparison::from(value))
}

/// Compare two XLSX packages under the cell-edit preservation rule.
#[wasm_bindgen(
    js_name = xlsxCompareCellEditPackages,
    unchecked_return_type = "XlsxPackageComparison"
)]
pub fn xlsx_compare_cell_edit_packages(source: &[u8], output: &[u8]) -> Result<JsValue, JsValue> {
    let value = anydoc::spreadsheet::xlsx_compare_cell_edit_packages(source, output)
        .map_err(native_error)?;
    to_js(&XlsxPackageComparison::from(value))
}

// ---------------------------------------------------------------------------
// TEMPORARY measurement probes. Removed before this change is finished.
// ---------------------------------------------------------------------------

/// Current size of this instance's linear memory, in bytes.
#[wasm_bindgen(js_name = __probeWasmMemoryBytes)]
pub fn __probe_wasm_memory_bytes() -> f64 {
    (core::arch::wasm32::memory_size(0) as f64) * 65536.0
}

/// Allocate and retain `count` small strings, returning total bytes. Isolates
/// the allocator from anydoc entirely.
#[wasm_bindgen(js_name = __probeAllocStrings)]
pub fn __probe_alloc_strings(count: u32) -> f64 {
    let mut held: Vec<String> = Vec::with_capacity(count as usize);
    for index in 0..count {
        held.push(format!("row {index} column 7 value"));
    }
    held.iter().map(|one| one.len()).sum::<usize>() as f64
}

/// Parse with source evidence and return only a count: all Rust, nothing
/// crosses the boundary but a number. Isolates the parse from the projection.
#[wasm_bindgen(js_name = __probeParseOnly)]
pub fn __probe_parse_only(bytes: &[u8], format: Option<Format>) -> Result<u32, JsValue> {
    let value = anydoc::to_document_with_source(bytes, format.map(anydoc::Format::from))
        .map_err(native_error)?;
    Ok(value.source.nodes.len() as u32)
}

/// Parse, then build the serde mirror structs in Rust, and return only a
/// count. Isolates the Rust-side projection from the JS materialisation.
#[wasm_bindgen(js_name = __probeMirrorOnly)]
pub fn __probe_mirror_only(bytes: &[u8], format: Option<Format>) -> Result<u32, JsValue> {
    let value = anydoc::to_document_with_source(bytes, format.map(anydoc::Format::from))
        .map_err(native_error)?;
    let nodes: Vec<SourceNode> = value
        .source
        .nodes
        .into_iter()
        .map(|node| SourceNode {
            locator: node.locator.into(),
            text: node.text,
            metadata: node.metadata.map(metadata),
        })
        .collect();
    Ok(nodes.len() as u32)
}

/// Parse, mirror, and serde-wasm-bindgen only the nodes. Isolates the
/// per-property JS reflection for the part that dominates the answer.
#[wasm_bindgen(js_name = __probeNodesToJs)]
pub fn __probe_nodes_to_js(bytes: &[u8], format: Option<Format>) -> Result<JsValue, JsValue> {
    let value = anydoc::to_document_with_source(bytes, format.map(anydoc::Format::from))
        .map_err(native_error)?;
    let nodes: Vec<SourceNode> = value
        .source
        .nodes
        .into_iter()
        .map(|node| SourceNode {
            locator: node.locator.into(),
            text: node.text,
            metadata: node.metadata.map(metadata),
        })
        .collect();
    to_js(&nodes)
}
