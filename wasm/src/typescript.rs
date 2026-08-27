//! TypeScript definitions wasm-bindgen cannot generate on its own.
//!
//! `toDocument` returns plain JS objects built with serde, so the declarations
//! here mirror the shapes produced by `document.rs` and must be kept in step
//! with it. The `code` on a thrown error is out of wasm-bindgen's reach the
//! same way; it mirrors `ConvertError::code` in the crate.

use wasm_bindgen::prelude::*;

#[wasm_bindgen(typescript_custom_section)]
const TYPESCRIPT: &str = r#"
/**
 * `code` on the `Error` a failed conversion throws. Conversion fails only
 * when no meaningful Markdown could be produced; producer quirks are
 * recovered or skipped instead. The crate's `io` code has no wasm
 * counterpart: there is no filesystem to read from.
 */
export type ConvertErrorCode =
  /** Unknown format, or one that cannot be converted (an image-only PDF). */
  | 'unsupported'
  /** Structurally unusable: no meaningful content could be extracted. */
  | 'malformed'
  /** Encrypted or password-protected. */
  | 'encrypted'
  /** Crossed a fixed safety limit (decompression, nesting, node count). */
  | 'resourceLimit'
  /** A part required for any meaningful output is absent. */
  | 'missingPart'

export interface Document {
  blocks: Array<Block>
  /**
   * Footnote and endnote bodies, referenced from text by a `noteRef`
   * inline.
   */
  notes: Array<Note>
  assets: Array<Asset>
}

export type BlockKind =
  | 'heading'
  | 'paragraph'
  | 'list'
  | 'table'
  | 'blockQuote'
  | 'codeBlock'
  | 'rule'
  | 'math'

export interface Block {
  kind: BlockKind
  /** heading: 1-6. */
  level?: number
  /** heading: stable anchor id when the document targets this heading. */
  anchor?: string
  /** heading, paragraph. */
  content?: Array<Inline>
  list?: List
  table?: Table
  /** blockQuote. */
  blocks?: Array<Block>
  /** codeBlock. */
  lang?: string
  /** codeBlock, math (LaTeX source without delimiters). */
  text?: string
}

export type InlineKind =
  | 'text'
  | 'link'
  | 'image'
  /** Zero-width marker for an internal link target at this position. */
  | 'anchor'
  | 'noteRef'
  | 'lineBreak'
  /** An inline formula. */
  | 'math'
  /** A checkbox control. */
  | 'checkbox'

export interface Inline {
  kind: InlineKind
  /** text; math (LaTeX source without delimiters). */
  text?: string
  /** text. */
  style?: Style
  /** link. */
  content?: Array<Inline>
  /** link. */
  target?: LinkTarget
  /** image. */
  alt?: string
  /** image. */
  source?: ImageSource
  /** anchor: the anchor id. */
  anchor?: string
  /** noteRef: the id of the note in `Document.notes`. */
  noteId?: string
  /** checkbox: its state. */
  checked?: boolean
}

/** Fully resolved character style. */
export interface Style {
  bold: boolean
  italic: boolean
  strike: boolean
  code: boolean
}

export type LinkTargetKind =
  /** Absolute URL with a scheme. */
  | 'external'
  /** Scheme-less relative reference, preserved as written. */
  | 'relative'
  /** Internal target: a heading anchor or an `anchor` inline. */
  | 'anchor'

export interface LinkTarget {
  kind: LinkTargetKind
  /** The URL, relative reference, or anchor id. */
  value: string
}

export type ImageSourceKind =
  /** Absolute URL with a scheme. */
  | 'external'
  /** Embedded image, carried in `Document.assets`. */
  | 'asset'
  /**
   * No usable source: the image's part is missing or unreadable and it has
   * no URL. Only the alt text remains.
   */
  | 'unavailable'

export interface ImageSource {
  kind: ImageSourceKind
  /** external. */
  url?: string
  /** asset: index into `Document.assets`. */
  assetId?: number
}

/** The marker family a list uses in the source document. */
export type MarkerKind =
  | 'bullet'
  | 'decimal'
  | 'lowerAlpha'
  | 'upperAlpha'
  | 'lowerRoman'
  | 'upperRoman'

export interface List {
  marker: MarkerKind
  /** Ordinal the first item counts from. */
  start: number
  items: Array<ListItem>
}

export interface ListItem {
  blocks: Array<Block>
  /**
   * Literal marker text that overrides the list marker when the source
   * number text cannot be reproduced from the marker and position alone
   * (composite number text such as `1-a)`).
   */
  markerLabel?: string
}

export type TableKind =
  /** A real data table. */
  | 'data'
  /** Layout scaffolding (text boxes, positioning tables). */
  | 'layout'

/**
 * Canonical table grid: every logical grid position appears exactly once.
 * Content and spans live on the origin slot, and each position a span covers
 * holds a `covered` slot pointing back at that origin.
 */
export interface Table {
  grid: Array<Array<CellSlot>>
  /** Number of leading rows that are header rows (0 = no header). */
  headerRows: number
  kind: TableKind
}

export type CellSlotKind = 'origin' | 'covered'

export interface CellSlot {
  kind: CellSlotKind
  /** origin. */
  cell?: Cell
  /** covered: row of the origin this position belongs to. */
  originRow?: number
  /** covered: column of the origin this position belongs to. */
  originCol?: number
}

export interface Cell {
  blocks: Array<Block>
  colSpan: number
  rowSpan: number
}

export type NoteKind = 'footnote' | 'endnote'

export interface Note {
  id: string
  kind: NoteKind
  blocks: Array<Block>
}

/**
 * An embedded binary asset (image, object payload). Bytes are always
 * retained, so a document stays self-contained.
 */
export interface Asset {
  /** Index into `Document.assets`, as referenced by an image source. */
  id: number
  /** MIME type, e.g. `image/png`. */
  mediaType: string
  /** Package part or stream the asset came from, for provenance. */
  originPart: string
  data: Uint8Array
}

/**
 * The native-evidence and lossless-writer shapes, spelled exactly as the
 * Node bindings spell them (`node/index.d.ts`), so one TypeScript type
 * satisfies both packages. Byte fields are `Uint8Array` here, where the Node
 * bindings say `Buffer`.
 */
/**
 * One edit in an ordered transaction. `operation` selects the fields used.
 * Locators must be copied unchanged from source evidence.
 */
export interface BatchEdit {
  operation: string
  locator?: SourceLocator
  locators?: Array<SourceLocator>
  text?: string
  original?: string
  author?: string
  date?: string
  lines?: Array<string>
  level?: number
  hidden?: boolean
  replacement?: Uint8Array
  latin?: string
  eastAsian?: string
  percent?: number
  paraId?: string
  newSlideId?: string
  newSlideNumber?: number
  number?: number
  boolean?: boolean
  cells?: Array<string | undefined | null>
  memberRows?: Array<number>
  rows?: Array<OptionalTextRow>
  values?: Array<ParagraphValue>
  items?: Array<ImageCaptionItem>
  endTexts?: Array<string>
  headingStyle?: string
  paraIds?: Array<string>
  address?: string
  reference?: string
  categories?: Array<string>
  series?: Array<PptxChartSeriesFill>
}

export interface DocumentWithSource {
  document: Document
  nodes: Array<SourceNode>
  projections: Array<TextProjection>
  losses: Array<SourceLoss>
}

export interface DocxCreateBlock {
  /** paragraph, heading, table, or styledTable. */
  kind: string
  text?: string
  level?: number
  rows?: Array<Array<string>>
  widths?: Array<number>
  headerFill?: string
}

export interface DocxCreateOptions {
  blocks: Array<DocxCreateBlock>
  title: string
  author: string
  createdAt: string
}

export interface DocxHeaderNormalizationResult {
  bytes: Uint8Array
  changed: boolean
  imageCount: number
}

export interface DocxImageFitResult {
  bytes: Uint8Array
  fitted: number
}

export interface DocxImagePaginationResult {
  bytes: Uint8Array
  changed: boolean
  imageCount: number
}

export interface DocxPackageInspect {
  paragraphs: number
  hyperlinks: number
  trackedChanges: number
  comments: number
  hiddenRuns: number
}

export interface ImageCaptionItem {
  image: Uint8Array
  caption: string
}

export interface NativeXmlAttribute {
  namespace?: string
  name: string
  value: string
}

/**
 * One entry in a lossless pre-order representation of a native XML tree.
 * `depth` reconstructs parentage and array order preserves mixed content.
 */
export interface NativeXmlNode {
  kind: string
  depth: number
  namespace?: string
  name?: string
  attributes: Array<NativeXmlAttribute>
  text?: string
}

export interface OptionalTextRow {
  cells: Array<string | undefined | null>
}

export interface ParagraphValue {
  paraId: string
  text: string
}

export interface PptxChartSeriesFill {
  name: string
  values: Array<number>
}

export interface PptxChartText {
  locator: SourceLocator
  kind: string
  value: string
}

export interface PptxComparison {
  originalFileName: string
  revisedFileName: string
  originalSlideCount: number
  revisedSlideCount: number
  comparedSlideCount: number
  addedSlides: number
  removedSlides: number
  changedSlides: number
  changeCount: number
  slides: Array<PptxSlideDiff>
}

export interface PptxDesignFacts {
  themeColors: Array<PptxThemeColor>
  fonts: Array<string>
  slides: Array<PptxSlideDesign>
}

export interface PptxProductionMetrics {
  fileName: string
  totalSlides: number
  hiddenSlides: number
  slideWordCount: number
  notesWordCount: number
  totalWordCount: number
  textBoxCount: number
  tableCount: number
  chartCount: number
  imageCount: number
  uniqueFonts: Array<string>
  nonThemeFonts: Array<string>
  animationsPresent: boolean
  hyperlinkCount: number
  interactivePresent: boolean
  videoCount: number
  audioCount: number
  mediaCount: number
  transitionCount: number
  slideWidthEmu: number
  slideHeightEmu: number
  aspectRatio: number
  smallFontRunCount: number
  denseSlideCount: number
  slides: Array<PptxSlideProductionMetrics>
}

export interface PptxSlideChange {
  kind: string
  label: string
  original: string
  revised: string
}

export interface PptxSlideDesign {
  slideNumber: number
  locator: SourceLocator
  background?: string
  fonts: Array<string>
}

export interface PptxSlideDiff {
  slideNumber: number
  status: string
  changes: Array<PptxSlideChange>
  original?: PptxSlideSnapshot
  revised?: PptxSlideSnapshot
}

export interface PptxSlideProductionMetrics {
  slideNumber: number
  locator: SourceLocator
  hidden: boolean
  wordCount: number
  notesWordCount: number
  textBoxCount: number
  tableCount: number
  chartCount: number
  imageCount: number
  hyperlinkCount: number
  videoCount: number
  audioCount: number
  mediaCount: number
  transitionCount: number
  animationsPresent: boolean
  smallFontRunCount: number
  dense: boolean
}

export interface PptxSlideSnapshot {
  slideNumber: number
  locator: SourceLocator
  text: string
  notes: string
  shapeCount: number
  textBoxCount: number
  tableCount: number
  chartCount: number
  imageCount: number
  hyperlinkCount: number
  videoCount: number
  audioCount: number
  mediaCount: number
  textBlocks: Array<string>
  hyperlinkTargets: Array<string>
  imageFingerprints: Array<string>
  chartFingerprints: Array<string>
  tableFingerprints: Array<string>
}

export interface PptxThemeColor {
  name: string
  value: string
}

export interface PptxTransform {
  x: number
  y: number
  cx: number
  cy: number
}

export interface PreservationEntry {
  part: string
  byteIdentical: boolean
  reason: string
}

export interface ProjectionOrigin {
  /** direct, synthetic, or composite. */
  kind: string
  source?: SourceLocator
  sources?: Array<SourceLocator>
  syntheticKind?: string
}

export interface SourceLocator {
  /**
   * Versioned, complete mutation address. Consumers must store and return
   * this value rather than rebuilding it from the display fields below.
   */
  opaque: string
  format: string
  part: string
  kind: string
  nativeId?: string
  nativeName?: string
  path: Array<number>
}

export interface SourceLoss {
  owner?: SourceLocator
  kind: string
  feature: string
}

/**
 * Stable, versioned evidence object. Fields which do not apply to `kind` are
 * absent. This deliberately mirrors the Rust evidence model without exposing
 * Rust's Debug format as an API.
 */
export interface SourceMetadata {
  schemaVersion: number
  kind: string
  nativeNodes?: Array<NativeXmlNode>
  relationshipId?: string
  mediaPart?: string
  embedded?: boolean
  format?: string
  capabilities?: Array<string>
  order?: number
  name?: string
  visibility?: string
  protected?: boolean
  dataValidationCount?: number
  address?: string
  rawValue?: string
  displayedValue?: string
  valueType?: string
  formula?: string
  cachedValue?: string
  styleIndex?: number
  style?: SpreadsheetCellStyle
  row?: number
  height?: number
  hidden?: boolean
  outlineLevel?: number
  min?: number
  max?: number
  width?: number
  localSheetId?: number
  displayName?: string
  reference?: string
  subject?: string
  relationshipType?: string
  shapeKind?: string
  transform?: PptxTransform
  slideTransform?: PptxTransform
  fillNodes?: Array<NativeXmlNode>
  presetGeometry?: string
  paragraphStyle?: string
  listLevel?: number
  placeholderType?: string
  placeholderIndex?: string
  chartType?: string
  categoryCount?: number
  seriesCount?: number
}

export interface SourceNode {
  locator: SourceLocator
  text?: string
  metadata?: SourceMetadata
}

export interface SpreadsheetCellStyle {
  numberFormat: string
  fontName: string
  fontSize?: number
  bold: boolean
  italic: boolean
  fill: string
  border: string
  horizontalAlignment: string
  verticalAlignment: string
  wrapText: boolean
  locked?: boolean
  hidden?: boolean
}

export interface TextProjection {
  paragraph: SourceLocator
  role: string
  start: number
  end: number
  origin: ProjectionOrigin
}

export interface WriteResult {
  bytes: Uint8Array
  preservation: Array<PreservationEntry>
}

export interface XlsxBatchCellEdit {
  sheet: SourceLocator
  address: string
  text?: string
  formula?: string
  clear?: boolean
  fillColor?: string
  wrapText?: boolean
}

export interface XlsxBatchColumnWidth {
  sheet: SourceLocator
  column: number
  width: number
}

export interface XlsxBuildCell {
  text?: string
  number?: number
  boolean?: boolean
  formula?: string
  styleIndex?: number
}

export interface XlsxBuildRow {
  cells: Array<XlsxBuildCell>
}

export interface XlsxBuildSheet {
  name: string
  rows: Array<XlsxBuildRow>
  columnWidths?: Array<number>
  rowHeights?: Array<number>
  autoFilter?: string
  visibility?: string
  protected?: boolean
  frozenRows?: number
  validations?: Array<XlsxBuildValidation>
}

export interface XlsxBuildStyle {
  bold?: boolean
  fontColor?: string
  fillColor?: string
  wrapText?: boolean
  horizontalAlignment?: string
  verticalAlignment?: string
  numberFormat?: string
}

export interface XlsxBuildValidation {
  sqref: string
  formula: string
}

export interface XlsxBuildWorkbook {
  sheets: Array<XlsxBuildSheet>
  styles?: Array<XlsxBuildStyle>
}

export interface XlsxImagePlacement {
  rowIndex: number
  columnIndex: number
  bytes: Uint8Array
  extension: string
}

export interface XlsxPackageComparison {
  passed: boolean
  comparedPartCount: number
  mismatchedParts: Array<string>
  missingParts: Array<string>
  extraParts: Array<string>
}

export interface XlsxPackageEvidence {
  parts: Array<string>
  drawings: Array<string>
  vmlDrawings: Array<string>
  controlProperties: Array<string>
  tableRefs: Array<string>
}

export interface XlsxRichTextRun {
  text: string
  fontColor?: string
}

export interface XlsxSheetConstraints {
  sheetName: string
  protected: boolean
  dataValidationCount: number
  hiddenState: string
}

export interface XlsxWorkbookConstraints {
  sheets: Array<XlsxSheetConstraints>
}
"#;
