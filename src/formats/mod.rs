//! One frontend per input format; each parses bytes into the document model.

pub(crate) mod csv;
pub mod detect;
mod doc;
pub(crate) mod docx;
mod epub;
mod odf;
pub mod pdf;
mod ppt;
mod pptx;
mod rtf;
mod sheet;

use crate::Format;
use crate::error::ConvertError;
use crate::model::{Document, DocumentWithSource, SourceMap};

pub fn parse(bytes: &[u8], format: Format) -> Result<Document, ConvertError> {
    match format {
        Format::Excel => sheet::parse(bytes),
        Format::Csv => csv::parse(bytes),
        Format::Docx => docx::parse(bytes),
        Format::Odt | Format::Ods | Format::Odp => odf::parse(bytes),
        Format::Pptx => pptx::parse(bytes),
        Format::Epub => epub::parse(bytes),
        Format::Rtf => rtf::parse(bytes),
        // RTF files wearing a .doc extension are common in the wild.
        Format::Doc if bytes.starts_with(b"{\\rtf") => rtf::parse(bytes),
        Format::Doc => doc::parse(bytes),
        Format::Ppt => ppt::parse(bytes),
        // pdf-inspector produces Markdown directly; there is no document
        // model for PDFs. `to_markdown_bytes` routes them to `pdf`.
        Format::Pdf => Err(ConvertError::Unsupported(
            "PDF converts directly to Markdown; use to_markdown or to_markdown_bytes".to_string(),
        )),
    }
}

/// Parse a document and retain any native source evidence its frontend
/// currently supports.
pub fn parse_with_source(bytes: &[u8], format: Format) -> Result<DocumentWithSource, ConvertError> {
    match format {
        Format::Docx => return docx::parse_with_source(bytes),
        Format::Pptx => return pptx::parse_with_source(bytes),
        Format::Excel => return sheet::parse_with_source(bytes),
        Format::Csv => return csv::parse_with_source(bytes),
        Format::Ods => {
            let document = odf::parse(bytes)?;
            let source = sheet::parse_ods_with_source(bytes)?.source;
            return Ok(DocumentWithSource { document, source });
        }
        _ => {}
    }
    parse(bytes, format)
        .map(|document| DocumentWithSource { document, source: SourceMap::default() })
}

pub fn docx_no_op(bytes: &[u8]) -> Result<Vec<u8>, ConvertError> {
    docx::no_op(bytes)
}

pub fn docx_replace_run_text(
    bytes: &[u8],
    locator: &crate::model::SourceLocator,
    replacement: &str,
) -> Result<Vec<u8>, ConvertError> {
    docx::replace_run_text(bytes, locator, replacement)
}

pub fn docx_parse_canonical_runs(
    marked: &str,
    run_count: usize,
) -> Result<Vec<(usize, String)>, ConvertError> {
    docx::parse_canonical_runs(marked, run_count)
}

pub fn docx_replace_paragraph_marked(
    bytes: &[u8],
    locator: &crate::model::SourceLocator,
    marked: &str,
) -> Result<Vec<u8>, ConvertError> {
    docx::replace_paragraph_marked(bytes, locator, marked)
}

pub fn docx_track_paragraph_replacement(
    bytes: &[u8],
    locator: &crate::model::SourceLocator,
    original: &str,
    replacement: &str,
    author: &str,
    date: &str,
) -> Result<Vec<u8>, ConvertError> {
    docx::track_paragraph_replacement(bytes, locator, original, replacement, author, date)
}

pub fn docx_accept_all_tracked_changes(bytes: &[u8]) -> Result<Vec<u8>, ConvertError> {
    docx::accept_all_tracked_changes(bytes)
}

pub fn docx_reject_all_tracked_changes(bytes: &[u8]) -> Result<Vec<u8>, ConvertError> {
    docx::reject_all_tracked_changes(bytes)
}

pub fn docx_delete_paragraph(
    bytes: &[u8],
    locator: &crate::model::SourceLocator,
) -> Result<Vec<u8>, ConvertError> {
    docx::delete_paragraph(bytes, locator)
}

pub fn docx_delete_section(
    bytes: &[u8],
    locator: &crate::model::SourceLocator,
    heading_style: &str,
) -> Result<Vec<u8>, ConvertError> {
    docx::delete_section(bytes, locator, heading_style)
}

pub fn docx_delete_between(
    bytes: &[u8],
    locator: &crate::model::SourceLocator,
    end_texts: &[String],
    boundary_heading_style: &str,
) -> Result<Vec<u8>, ConvertError> {
    docx::delete_between(bytes, locator, end_texts, boundary_heading_style)
}

pub fn docx_set_paragraph_level(
    bytes: &[u8],
    locator: &crate::model::SourceLocator,
    level: u32,
) -> Result<Vec<u8>, ConvertError> {
    docx::set_paragraph_level(bytes, locator, level)
}

pub fn docx_insert_paragraph_after(
    bytes: &[u8],
    locator: &crate::model::SourceLocator,
    para_id: &str,
    text: &str,
) -> Result<Vec<u8>, ConvertError> {
    docx::insert_paragraph_after(bytes, locator, para_id, text)
}

pub fn docx_replace_image(
    bytes: &[u8],
    locator: &crate::model::SourceLocator,
    replacement: &[u8],
) -> Result<Vec<u8>, ConvertError> {
    docx::replace_image(bytes, locator, replacement)
}

pub fn docx_fill_table_row_cells(
    bytes: &[u8],
    locator: &crate::model::SourceLocator,
    cells: &[Option<String>],
) -> Result<Vec<u8>, ConvertError> {
    docx::fill_table_row_cells(bytes, locator, cells)
}

pub fn docx_expand_table_row_group(
    bytes: &[u8],
    locator: &crate::model::SourceLocator,
    member_rows: &[u32],
    rows: &[Vec<Option<String>>],
    para_ids: &[String],
) -> Result<Vec<u8>, ConvertError> {
    docx::expand_table_row_group(bytes, locator, member_rows, rows, para_ids)
}

pub fn docx_expand_paragraph_group(
    bytes: &[u8],
    members: &[crate::model::SourceLocator],
    values: &[(String, String)],
) -> Result<Vec<u8>, ConvertError> {
    docx::expand_paragraph_group(bytes, members, values)
}

pub fn docx_expand_image_caption_pairs(
    bytes: &[u8],
    caption: &crate::model::SourceLocator,
    items: &[(Vec<u8>, String)],
    para_ids: &[String],
) -> Result<Vec<u8>, ConvertError> {
    docx::expand_image_caption_pairs(bytes, caption, items, para_ids)
}

pub fn docx_normalize_fragmented_header(
    bytes: &[u8],
) -> Result<(Vec<u8>, bool, usize), ConvertError> {
    docx::normalize_fragmented_header(bytes)
}

pub fn docx_split_images_into_pages(bytes: &[u8]) -> Result<(Vec<u8>, bool, usize), ConvertError> {
    docx::split_images_into_pages(bytes)
}

pub fn docx_fit_images(bytes: &[u8], width_emu: u64) -> Result<(Vec<u8>, usize), ConvertError> {
    docx::fit_images(bytes, width_emu)
}
