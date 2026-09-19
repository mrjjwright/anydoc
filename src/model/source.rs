use crate::model::Document;

/// A normalized document paired with native source evidence.
#[derive(Debug, Clone)]
pub struct DocumentWithSource {
    /// The existing format-neutral document model.
    pub document: Document,
    /// Native identities collected while producing the document.
    pub source: SourceMap,
}

/// Source identity retained alongside the normalized document model.
///
/// Locators describe native input nodes without making normalized blocks and
/// inlines depend on one file format. Frontends may add entries as they parse;
/// consumers that only need normalized content can ignore the source map.
#[derive(Debug, Clone, Default)]
pub struct SourceMap {
    /// Native nodes in source traversal order.
    pub nodes: Vec<SourceNode>,
    /// Mappings from normalized text ranges to their native or synthetic
    /// origins.
    pub projections: Vec<TextProjection>,
    /// Source constructs that were skipped, flattened or only partially
    /// represented in the normalized document.
    pub losses: Vec<SourceLoss>,
}

/// One explicit limitation in the normalized projection.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct SourceLoss {
    /// Nearest native node that owns the construct.
    pub owner: Option<SourceLocator>,
    /// Stable class of loss.
    pub kind: SourceLossKind,
    /// Native element or feature name.
    pub feature: String,
}

/// How source evidence was reduced by normalization.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
#[non_exhaustive]
pub enum SourceLossKind {
    /// A wrapper was removed while its visible content was retained.
    Flattened,
    /// Source content was intentionally omitted from the visible projection.
    Skipped,
    /// Only part of the native construct is represented.
    Partial,
}

/// One range in a normalized paragraph text stream and how it was produced.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct TextProjection {
    /// The normalized range this evidence describes.
    pub target: NormalizedTextRange,
    /// Whether the text came directly from native text, was synthesized, or
    /// combines several native sources.
    pub origin: ProjectionOrigin,
}

/// A UTF-8 byte range in one normalized text stream.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct NormalizedTextRange {
    /// Native paragraph whose normalized projection owns this stream.
    pub paragraph: SourceLocator,
    /// Which text stream within the paragraph the range addresses.
    pub role: NormalizedTextRole,
    /// Inclusive UTF-8 byte offset.
    pub start: u32,
    /// Exclusive UTF-8 byte offset.
    pub end: u32,
}

/// Separate normalized text streams owned by a paragraph.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
#[non_exhaustive]
pub enum NormalizedTextRole {
    /// Text represented by the paragraph's normalized inline content.
    Content,
    /// A list marker represented outside the paragraph's inline content.
    ListLabel,
}

/// How normalized text relates to native source nodes.
#[derive(Debug, Clone, PartialEq, Eq)]
#[non_exhaustive]
pub enum ProjectionOrigin {
    /// Text emitted directly from one native source node.
    Direct {
        /// The native node that supplied the text.
        source: SourceLocator,
    },
    /// Text inserted by the normalizer rather than read from a native text
    /// node.
    Synthetic {
        /// Why the text was inserted.
        kind: SyntheticTextKind,
    },
    /// Text computed from more than one native source node.
    Composite {
        /// Every native node used to compute the text.
        sources: Vec<SourceLocator>,
    },
}

/// Known reasons normalized text is synthetic.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
#[non_exhaustive]
pub enum SyntheticTextKind {
    /// A list marker resolved from numbering definitions and counters.
    ListLabel,
    /// A heading number inserted into heading content.
    HeadingNumber,
}

/// One native source node retained during parsing.
#[derive(Debug, Clone)]
pub struct SourceNode {
    /// The node's native address.
    pub locator: SourceLocator,
    /// Native text before the normalized model combines or restructures it.
    pub text: Option<String>,
    /// Format-specific facts that do not belong in the normalized model.
    pub metadata: Option<SourceMetadata>,
}

/// Native facts retained for source kinds that need more than a locator and text.
#[derive(Debug, Clone, PartialEq)]
#[non_exhaustive]
pub enum SourceMetadata {
    /// A complete native DOCX element retained outside the normalized flow.
    DocxNative {
        /// The native XML tree.
        element: NativeElement,
    },
    /// A DOCX image relationship and its resolved media part.
    DocxImage {
        /// Relationship ID used by the drawing.
        relationship_id: String,
        /// Resolved package media part when internal.
        media_part: Option<String>,
    },
    /// Complete native DOCX paragraph properties.
    DocxParagraph {
        /// The `w:pPr` tree, absent when the paragraph has no properties.
        properties: Option<NativeElement>,
    },
    /// Complete native DOCX run properties.
    DocxRun {
        /// The `w:rPr` tree, absent when the run has no properties.
        properties: Option<NativeElement>,
        /// Whether this run is contained by a `w:hyperlink` element.
        hyperlink: bool,
    },
    /// Complete native PPTX paragraph properties.
    PptxParagraph {
        /// The `a:pPr` tree, absent when the paragraph has no properties.
        properties: Option<NativeElement>,
    },
    /// Complete native PPTX run properties.
    PptxRun {
        /// The `a:rPr` tree, absent when the run has no properties.
        properties: Option<NativeElement>,
    },
    /// Native and slide-resolved drawing facts for one PPTX shape.
    PptxShape(PptxShapeSource),
    /// Counts and type of one existing PowerPoint chart.
    PptxChart {
        /// DrawingML chart type, such as `barChart`.
        chart_type: String,
        /// How many category slots the chart already has.
        category_count: u32,
        /// How many series the chart already has.
        series_count: u32,
    },
    /// Native relationship behind one PPTX picture.
    PptxImage {
        /// Relationship id used by `a:blip/@r:embed` or `@r:link`.
        relationship_id: String,
        /// Whether the relationship is embedded rather than linked.
        embedded: bool,
        /// Resolved package media part when the image is embedded.
        media_part: Option<String>,
    },
    /// The parser family that supplied a workbook's evidence.
    Workbook {
        /// `xlsx`, `xls`, `xlsb`, `ods`, or `csv`.
        format: String,
        /// Mutations this exact parser/writer pair can safely apply.
        capabilities: Vec<String>,
    },
    /// One sheet's workbook-order and visibility facts.
    Sheet {
        /// Zero-based workbook order.
        order: u32,
        /// Native sheet name.
        name: String,
        /// Visibility exactly as the source parser reports it.
        visibility: SpreadsheetSheetVisibility,
        /// Whether the worksheet has `sheetProtection`.
        protected: bool,
        /// How many `dataValidation` records the worksheet declares.
        data_validation_count: u32,
        /// Every validation the worksheet declares, one entry each, as
        /// `sqref|type|operator|formula1|formula2`.
        data_validations: Vec<String>,
        /// Every conditional formatting rule the worksheet declares, one entry
        /// each, as `sqref|type|operator|priority|text`.
        conditional_formats: Vec<String>,
        /// Merged regions, as the worksheet states them.
        merges: Vec<String>,
        /// Rows held by a frozen pane, zero when none are.
        frozen_rows: u32,
        /// Columns held by a frozen pane, zero when none are.
        frozen_columns: u32,
        /// Worksheet auto-filter range, empty when none is present.
        auto_filter: String,
        /// Tab colour as 8-digit ARGB, empty when the sheet states none.
        tab_color: String,
        /// Whether the first sheet view draws grid lines.
        show_grid_lines: bool,
        /// Declared default row height in points.
        default_row_height: Option<f64>,
        /// Declared default column width in character units.
        default_column_width: Option<f64>,
        /// Plain notes, one entry each, as `cell|author|text`.
        notes: Vec<String>,
        /// Comment threads, one entry each, as `cell|author|done|text`, with
        /// the messages of the thread separated by ` / `.
        comments: Vec<String>,
        /// Pictures, shapes and charts on the sheet, as `kind|name`.
        drawings: Vec<String>,
        /// Sparkline groups, one entry each, as `type|source|cell`.
        sparklines: Vec<String>,
    },
    /// One native spreadsheet cell.
    Cell(Box<SpreadsheetCellSource>),
    /// Native worksheet row properties.
    SpreadsheetRow(SpreadsheetRowSource),
    /// Native worksheet column-range properties.
    SpreadsheetColumn(SpreadsheetColumnSource),
    /// A workbook defined name.
    SpreadsheetDefinedName {
        /// Defined name as stored by Excel.
        name: String,
        /// Formula or reference owned by the name.
        formula: String,
        /// Sheet scope, or `None` for workbook scope.
        local_sheet_id: Option<u32>,
    },
    /// A native XLSX table definition.
    SpreadsheetTable {
        /// Internal table name.
        name: String,
        /// Name shown in Excel.
        display_name: String,
        /// Native table range.
        reference: String,
        /// Name of the sheet the table sits on.
        sheet_name: String,
        /// Built-in table style, empty when the table states none.
        style: String,
        /// Whether the table shows a header row.
        show_headers: bool,
        /// Whether the table shows a totals row.
        show_totals: bool,
        /// Whether column stripes are on.
        show_banded_columns: bool,
        /// Whether the header auto-filter is present.
        show_filter_button: bool,
        /// Column names in table order.
        columns: Vec<String>,
    },
    /// Preserved spreadsheet content that is not yet addressable or editable.
    SpreadsheetUnsupported {
        /// Plain category of the preserved object.
        subject: String,
        /// Package part or relationship evidence identifying it.
        relationship_type: String,
    },
}

/// Typed drawing evidence needed to inspect and select PPTX shapes safely.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct PptxShapeSource {
    /// Native element kind: `sp`, `pic`, `graphicFrame`, `cxnSp`, or `grpSp`.
    pub kind: String,
    /// Native transform in the owning coordinate space.
    pub transform: Option<PptxTransform>,
    /// Effective slide coordinates. Equal to `transform` outside groups.
    pub slide_transform: Option<PptxTransform>,
    /// Complete direct fill element, if the shape states one.
    pub fill: Option<NativeElement>,
    /// Preset geometry name, if present.
    pub preset_geometry: Option<String>,
    /// Placeholder role, such as title or body.
    pub placeholder_type: Option<String>,
    /// Placeholder index used to join the shape to its layout definition.
    pub placeholder_index: Option<String>,
}

/// A DrawingML rectangle in English Metric Units.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct PptxTransform {
    /// Horizontal offset.
    pub x: i64,
    /// Vertical offset.
    pub y: i64,
    /// Width.
    pub cx: i64,
    /// Height.
    pub cy: i64,
}

/// A namespace-aware native XML element retained as evidence.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct NativeElement {
    /// Resolved namespace URI.
    pub namespace: Option<String>,
    /// Local element name.
    pub name: String,
    /// Attributes in source order.
    pub attributes: Vec<NativeAttribute>,
    /// Child elements and text in source order.
    pub children: Vec<NativeNode>,
}

/// One native XML attribute.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct NativeAttribute {
    /// Resolved namespace URI.
    pub namespace: Option<String>,
    /// Local attribute name.
    pub name: String,
    /// Attribute value.
    pub value: String,
}

/// Native XML content in source order.
#[derive(Debug, Clone, PartialEq, Eq)]
pub enum NativeNode {
    /// A nested element.
    Element(NativeElement),
    /// Character data.
    Text(String),
}

/// Visibility of a spreadsheet sheet.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
#[non_exhaustive]
pub enum SpreadsheetSheetVisibility {
    /// Visible in the workbook interface.
    Visible,
    /// Hidden but user-unhideable.
    Hidden,
    /// Excel's stronger hidden state.
    VeryHidden,
    /// The source format or parser does not provide visibility.
    Unknown,
}

/// Native evidence for one spreadsheet cell.
#[derive(Debug, Clone, PartialEq)]
pub struct SpreadsheetCellSource {
    /// A1 address within the owning sheet.
    pub address: String,
    /// Unnormalized value supplied by the parser.
    pub raw_value: String,
    /// Display-oriented text produced by the parser without changing the raw value.
    pub displayed_value: String,
    /// Native value category supplied by the parser.
    pub value_type: SpreadsheetValueType,
    /// Formula text as supplied by the parser; absent when unavailable.
    pub formula: Option<String>,
    /// Cached formula result when the parser supplies one.
    pub cached_value: Option<String>,
    /// Native XLSX cell style index (`c/@s`), when the container supplies one.
    pub style_index: Option<u32>,
    /// Resolved style facts behind `style_index`, when XLSX supplies them.
    pub style: Option<SpreadsheetCellStyle>,
}

/// Resolved XLSX cell style facts needed by inspection and safe editing.
#[derive(Debug, Clone, Default, PartialEq)]
pub struct SpreadsheetCellStyle {
    /// Built-in identifier or custom number format code.
    pub number_format: String,
    /// Resolved font family.
    pub font_name: String,
    /// Resolved font size in points.
    pub font_size: Option<f64>,
    /// Whether the resolved font is bold.
    pub bold: bool,
    /// Whether the resolved font is italic.
    pub italic: bool,
    /// Resolved font colour as 8-digit ARGB, or `theme:N`, empty when unstated.
    pub font_color: String,
    /// Resolved underline: empty, `single` or `double`.
    pub underline: String,
    /// Whether the resolved font is struck through.
    pub strike: bool,
    /// Stable summary of the native fill definition.
    pub fill: String,
    /// Stable summary of the native border definition.
    pub border: String,
    /// Resolved horizontal alignment.
    pub horizontal_alignment: String,
    /// Resolved vertical alignment.
    pub vertical_alignment: String,
    /// Whether text wrapping is enabled.
    pub wrap_text: bool,
    /// Whether text shrinks to fit the column.
    pub shrink_to_fit: bool,
    /// Resolved text rotation in degrees.
    pub text_rotation: i32,
    /// Resolved indent steps.
    pub indent: u32,
    /// Cell protection lock flag when stated.
    pub locked: Option<bool>,
    /// Cell formula-hidden flag when stated.
    pub hidden: Option<bool>,
}

/// Native row layout evidence.
#[derive(Debug, Clone, PartialEq)]
pub struct SpreadsheetRowSource {
    /// One-based row number.
    pub row: u32,
    /// Custom row height in points.
    pub height: Option<f64>,
    /// Whether the row is hidden.
    pub hidden: bool,
    /// Native outline level.
    pub outline_level: u32,
}

/// Native column-range layout evidence.
#[derive(Debug, Clone, PartialEq)]
pub struct SpreadsheetColumnSource {
    /// First one-based column covered by this definition.
    pub min: u32,
    /// Last one-based column covered by this definition.
    pub max: u32,
    /// Custom column width.
    pub width: Option<f64>,
    /// Whether the column range is hidden.
    pub hidden: bool,
    /// Native outline level.
    pub outline_level: u32,
}

/// Value categories exposed by the spreadsheet parser.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
#[non_exhaustive]
pub enum SpreadsheetValueType {
    /// Empty cell.
    Empty,
    /// String.
    String,
    /// Floating-point number.
    Float,
    /// Integer.
    Integer,
    /// Boolean.
    Boolean,
    /// Spreadsheet error.
    Error,
    /// Date or time serial interpreted by the parser.
    DateTime,
    /// ISO date-time text typed by the parser.
    DateTimeIso,
    /// ISO duration text typed by the parser.
    DurationIso,
}

/// A format-neutral address for a node in the source file.
#[derive(Debug, Clone, PartialEq, Eq, Hash)]
pub struct SourceLocator {
    /// Source format, such as `docx` or `pptx`.
    pub format: String,
    /// Package part or binary stream containing the node.
    pub part: String,
    /// Native node type within that format.
    pub kind: SourceNodeKind,
    /// Native identifier when the format supplies one.
    pub native_id: Option<String>,
    /// Native display name when the format stores one separately from its id.
    pub native_name: Option<String>,
    /// Source-order address within the part. Its meaning is defined by the
    /// frontend; DOCX uses `[paragraph]` and `[paragraph, run]`.
    pub path: Vec<u32>,
}

/// The native node types needed for precise text provenance.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
#[non_exhaustive]
pub enum SourceNodeKind {
    /// A native package part whose contents affect or preserve document meaning.
    PackagePart,
    /// A DOCX style definition.
    Style,
    /// DOCX section properties.
    SectionProperties,
    /// Source content preserved but not interpreted by the normalized model.
    Unknown,
    /// A spreadsheet workbook or CSV file.
    Workbook,
    /// A workbook sheet.
    Sheet,
    /// A spreadsheet or CSV cell.
    Cell,
    /// A native spreadsheet column range.
    Column,
    /// A workbook defined name.
    DefinedName,
    /// A native DOCX table.
    Table,
    /// A native DOCX table row.
    Row,
    /// A native DOCX table cell.
    TableCell,
    /// A native presentation slide.
    Slide,
    /// A presentation picture with its native relationship identity.
    Image,
    /// A slide's speaker-notes part.
    Notes,
    /// A native drawing shape or graphic frame.
    Shape,
    /// A native text body owned by a shape or table cell.
    TextBody,
    /// A native paragraph.
    Paragraph,
    /// A native text run within a paragraph.
    Run,
    /// An editable PowerPoint chart part.
    Chart,
}
