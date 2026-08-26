//! anydoc converts documents to GitHub-Flavored Markdown.
//!
//! Recovery and skipped-content events are reported through the [`log`]
//! facade (debug/warn level); logging never changes conversion behavior and
//! its messages are not a stable API.

#![warn(missing_docs)]

pub mod model;
pub mod office_create;
pub mod office_read;
pub mod presentation;
pub mod presentation_analysis;
pub mod spreadsheet;

mod error;
mod formats;
mod package;
mod render;
mod shared;

pub use error::ConvertError;

use render::markdown::document_to_markdown;

use std::path::Path;

/// Input format. Selects the parser; container variants that share a parser
/// (docm, xlsm, ...) map onto these via [`Format::from_bytes`] or
/// [`Format::from_extension`].
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub enum Format {
    /// Binary Word 97-2003 (`.doc`).
    Doc,
    /// WordprocessingML (`.docx`, `.docm`), both Transitional and Strict.
    Docx,
    /// OpenDocument Text (`.odt`).
    Odt,
    /// Converted with [pdf-inspector], which emits Markdown directly:
    /// [`to_document`] is unsupported for PDFs. Scanned/image-only PDFs
    /// (needing OCR) error as unsupported.
    ///
    /// [pdf-inspector]: https://github.com/firecrawl/pdf-inspector
    Pdf,
    /// Binary PowerPoint 97-2003 (`.ppt`, `.pps`, `.pot`).
    Ppt,
    /// PresentationML (`.pptx`, `.pptm`, `.ppsx`, `.ppsm`).
    Pptx,
    /// Rich Text Format (`.rtf`).
    Rtf,
    /// EPUB 2 and 3 (`.epub`).
    Epub,
    /// Excel workbooks: `.xlsx`, `.xlsm`, binary `.xlsb`, and legacy
    /// OLE-based `.xls`.
    Excel,
    /// OpenDocument Spreadsheet (`.ods`).
    Ods,
    /// OpenDocument Presentation (`.odp`).
    Odp,
    /// Delimiter-separated text (`.csv`). Carries no signature, so it has to
    /// be named rather than detected.
    Csv,
}

impl Format {
    /// Detect the format from the content itself: the signature and identity
    /// each container specification designates (PDF header, RTF open group,
    /// OLE stream names, ZIP package mimetype/content types). Plain-text
    /// formats (CSV) carry no signature and return `None`; so does anything
    /// unrecognized.
    pub fn from_bytes(bytes: &[u8]) -> Option<Format> {
        formats::detect::from_bytes(bytes)
    }

    /// The format a bare extension names (no leading dot), matched
    /// case-insensitively. `None` for anything unrecognized.
    pub fn from_extension(ext: &str) -> Option<Format> {
        Some(match ext.to_ascii_lowercase().as_str() {
            "doc" => Format::Doc,
            "docx" | "docm" => Format::Docx,
            "odt" => Format::Odt,
            "pdf" => Format::Pdf,
            "pptx" | "pptm" | "ppsx" | "ppsm" => Format::Pptx,
            "ppt" | "pps" | "pot" => Format::Ppt,
            "rtf" => Format::Rtf,
            "epub" => Format::Epub,
            "xlsx" | "xlsm" | "xlsb" | "xls" => Format::Excel,
            "ods" => Format::Ods,
            "odp" => Format::Odp,
            "csv" => Format::Csv,
            _ => return None,
        })
    }

    /// The format a path's extension names. `None` when the path has no
    /// extension or names nothing recognized.
    pub fn from_path(path: &Path) -> Option<Format> {
        path.extension().and_then(|e| e.to_str()).and_then(Format::from_extension)
    }
}

/// Convert a document file to Markdown. The format is detected from the
/// file content ([`Format::from_bytes`]); the extension is the fallback for
/// signature-less formats (CSV) and unrecognizable containers.
pub fn to_markdown(path: impl AsRef<Path>) -> Result<String, ConvertError> {
    let path = path.as_ref();
    let bytes = std::fs::read(path)?;
    let Some(format) = Format::from_bytes(&bytes).or_else(|| Format::from_path(path)) else {
        return Err(ConvertError::Unsupported(format!(
            "unrecognized file content and extension: {}",
            path.display()
        )));
    };
    to_markdown_bytes(&bytes, format)
}

/// Convert an in-memory document to Markdown. Pass a [`Format`] to select the
/// parser, or `None` to detect it from the content ([`Format::from_bytes`]),
/// which signature-less formats (CSV) have to name explicitly.
pub fn to_markdown_bytes(
    bytes: &[u8],
    format: impl Into<Option<Format>>,
) -> Result<String, ConvertError> {
    let format = resolve_format(bytes, format.into())?;
    // PDFs convert to Markdown directly (pdf-inspector) without passing
    // through the document model.
    if format == Format::Pdf {
        return formats::pdf::to_markdown(bytes);
    }
    if format == Format::Csv {
        return formats::csv::to_markdown(bytes);
    }
    Ok(document_to_markdown(&to_document(bytes, format)?))
}

/// Parse an in-memory document into the document model. Pass a [`Format`] to
/// select the parser, or `None` to detect it from the content.
///
/// Unsupported for [`Format::Pdf`]: PDF conversion produces Markdown
/// directly and has no document-model form; use [`to_markdown_bytes`].
pub fn to_document(
    bytes: &[u8],
    format: impl Into<Option<Format>>,
) -> Result<model::Document, ConvertError> {
    formats::parse(bytes, resolve_format(bytes, format.into())?)
}

/// Parse an in-memory document into the normalized model and retain native
/// source identities alongside it. Formats that do not yet collect source
/// evidence return an empty source map.
pub fn to_document_with_source(
    bytes: &[u8],
    format: impl Into<Option<Format>>,
) -> Result<model::DocumentWithSource, ConvertError> {
    formats::parse_with_source(bytes, resolve_format(bytes, format.into())?)
}

/// Validate a DOCX package and return its bytes without reserializing it.
pub fn docx_no_op(bytes: &[u8]) -> Result<Vec<u8>, ConvertError> {
    formats::docx_no_op(bytes)
}

/// Replace text in one simple DOCX run using a locator returned by
/// [`to_document_with_source`]. Complex runs are refused rather than
/// flattened.
pub fn docx_replace_run_text(
    bytes: &[u8],
    locator: &model::SourceLocator,
    replacement: &str,
) -> Result<Vec<u8>, ConvertError> {
    formats::docx_replace_run_text(bytes, locator, replacement)
}

/// Validate canonical DOCX run markers and return replacement text indexed by
/// the native run each marker owns. Missing, duplicate, crossed, unbalanced,
/// foreign and loose content is refused.
pub fn docx_parse_canonical_runs(
    marked: &str,
    run_count: usize,
) -> Result<Vec<(usize, String)>, ConvertError> {
    formats::docx_parse_canonical_runs(marked, run_count)
}

/// Replace one DOCX paragraph using canonical run markers and a paragraph
/// locator returned by [`to_document_with_source`]. The output is reopened
/// through AnyDoc before it is returned.
pub fn docx_replace_paragraph_marked(
    bytes: &[u8],
    locator: &model::SourceLocator,
    marked: &str,
) -> Result<Vec<u8>, ConvertError> {
    formats::docx_replace_paragraph_marked(bytes, locator, marked)
}

/// Replace one exact stretch of paragraph text and record a native Word
/// deletion and insertion with the supplied reviewer identity and date.
pub fn docx_track_paragraph_replacement(
    bytes: &[u8],
    locator: &model::SourceLocator,
    original: &str,
    replacement: &str,
    author: &str,
    date: &str,
) -> Result<Vec<u8>, ConvertError> {
    formats::docx_track_paragraph_replacement(bytes, locator, original, replacement, author, date)
}

/// Accept all tracked insertions and deletions in the DOCX.
pub fn docx_accept_all_tracked_changes(bytes: &[u8]) -> Result<Vec<u8>, ConvertError> {
    formats::docx_accept_all_tracked_changes(bytes)
}

/// Reject all tracked insertions and deletions in the DOCX.
pub fn docx_reject_all_tracked_changes(bytes: &[u8]) -> Result<Vec<u8>, ConvertError> {
    formats::docx_reject_all_tracked_changes(bytes)
}

/// Delete one DOCX paragraph using reader-produced evidence.
pub fn docx_delete_paragraph(
    bytes: &[u8],
    locator: &model::SourceLocator,
) -> Result<Vec<u8>, ConvertError> {
    formats::docx_delete_paragraph(bytes, locator)
}

/// Delete an addressed DOCX heading and following body-level blocks until
/// the next paragraph with the same heading style. The next heading remains.
pub fn docx_delete_section(
    bytes: &[u8],
    locator: &model::SourceLocator,
    heading_style: &str,
) -> Result<Vec<u8>, ConvertError> {
    formats::docx_delete_section(bytes, locator, heading_style)
}

/// Delete an addressed DOCX paragraph and following body-level blocks until
/// an end text or boundary heading. The matching boundary remains.
pub fn docx_delete_between(
    bytes: &[u8],
    locator: &model::SourceLocator,
    end_texts: &[String],
    boundary_heading_style: &str,
) -> Result<Vec<u8>, ConvertError> {
    formats::docx_delete_between(bytes, locator, end_texts, boundary_heading_style)
}

/// Change the existing numbering level of one DOCX paragraph. Paragraphs
/// without `w:ilvl` are refused.
pub fn docx_set_paragraph_level(
    bytes: &[u8],
    locator: &model::SourceLocator,
    level: u32,
) -> Result<Vec<u8>, ConvertError> {
    formats::docx_set_paragraph_level(bytes, locator, level)
}

/// Clone an addressed DOCX paragraph after itself, assigning the requested
/// unused `paraId` and replacing its text by Glinda's current rule.
pub fn docx_insert_paragraph_after(
    bytes: &[u8],
    locator: &model::SourceLocator,
    para_id: &str,
    text: &str,
) -> Result<Vec<u8>, ConvertError> {
    formats::docx_insert_paragraph_after(bytes, locator, para_id, text)
}

/// Replace the package media bytes behind one reader-produced DOCX image
/// locator. The drawing placement and relationship remain unchanged.
pub fn docx_replace_image(
    bytes: &[u8],
    locator: &model::SourceLocator,
    replacement: &[u8],
) -> Result<Vec<u8>, ConvertError> {
    formats::docx_replace_image(bytes, locator, replacement)
}

/// Fill the first paragraph of addressed row cells, preserving table structure.
pub fn docx_fill_table_row_cells(
    bytes: &[u8],
    locator: &model::SourceLocator,
    cells: &[Option<String>],
) -> Result<Vec<u8>, ConvertError> {
    formats::docx_fill_table_row_cells(bytes, locator, cells)
}

/// Replace a table row group with clones of its first row. Every descendant
/// paragraph clone receives a fresh caller-supplied `paraId` in source order.
pub fn docx_expand_table_row_group(
    bytes: &[u8],
    locator: &model::SourceLocator,
    member_rows: &[u32],
    rows: &[Vec<Option<String>>],
    para_ids: &[String],
) -> Result<Vec<u8>, ConvertError> {
    formats::docx_expand_table_row_group(bytes, locator, member_rows, rows, para_ids)
}

/// Replace a consecutive DOCX paragraph group with clones of its first
/// member. Each value carries a fresh caller-supplied `paraId` and text.
pub fn docx_expand_paragraph_group(
    bytes: &[u8],
    members: &[model::SourceLocator],
    values: &[(String, String)],
) -> Result<Vec<u8>, ConvertError> {
    formats::docx_expand_paragraph_group(bytes, members, values)
}

/// Replace an addressed image-and-caption template with caller-provided
/// image bytes and captions. Each output image and caption paragraph receives
/// a fresh caller-supplied `paraId` in source order.
pub fn docx_expand_image_caption_pairs(
    bytes: &[u8],
    caption: &model::SourceLocator,
    items: &[(Vec<u8>, String)],
    para_ids: &[String],
) -> Result<Vec<u8>, ConvertError> {
    formats::docx_expand_image_caption_pairs(bytes, caption, items, para_ids)
}

/// Replace a DOCX header made from several positioned image fragments with a
/// renderer-safe text header and return the original fragment count.
pub fn docx_normalize_fragmented_header(
    bytes: &[u8],
) -> Result<(Vec<u8>, bool, usize), ConvertError> {
    formats::docx_normalize_fragmented_header(bytes)
}

/// Split a DOCX paragraph containing several drawing runs into one paragraph
/// per drawing, with explicit page breaks after the first.
pub fn docx_split_images_into_pages(bytes: &[u8]) -> Result<(Vec<u8>, bool, usize), ConvertError> {
    formats::docx_split_images_into_pages(bytes)
}

/// Resize every PNG-backed DOCX drawing to one display width while preserving
/// each image's intrinsic aspect ratio.
pub fn docx_fit_images(bytes: &[u8], width_emu: u64) -> Result<(Vec<u8>, usize), ConvertError> {
    formats::docx_fit_images(bytes, width_emu)
}

fn resolve_format(bytes: &[u8], format: Option<Format>) -> Result<Format, ConvertError> {
    format.or_else(|| Format::from_bytes(bytes)).ok_or_else(|| {
        ConvertError::Unsupported("unrecognized file content: name the format explicitly".into())
    })
}
