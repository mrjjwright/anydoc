//! PDF frontend for the shared document model.

use crate::error::ConvertError;
use crate::model::{
    Block, Cell, Document, Inline, List, ListItem, MarkerKind, Style, Table, TableKind,
};
use pdf_inspector::{PdfError, StructuredBlock, StructuredPage};

pub fn parse(bytes: &[u8]) -> Result<Document, ConvertError> {
    let extracted = pdf_inspector::extract_structured_pages_mem(bytes, None).map_err(map_error)?;
    if extracted.pages.is_empty() {
        return Err(ConvertError::Unsupported("PDF has no pages".to_string()));
    }
    let mut blocks = Vec::new();
    for page in extracted.pages {
        if page.needs_ocr {
            log::warn!("PDF page {} needs OCR and has no reliable native content", page.page + 1);
        }
        blocks.extend(page_blocks(page));
    }
    if blocks.is_empty() {
        return Err(ConvertError::Unsupported(
            "PDF has no extractable native content: OCR is required".to_string(),
        ));
    }
    Ok(Document { blocks, notes: Vec::new(), assets: Vec::new() })
}

fn page_blocks(page: StructuredPage) -> Vec<Block> {
    let mut output = Vec::new();
    let mut blocks = page.blocks.into_iter().peekable();
    while let Some(block) = blocks.next() {
        if block.kind == "tableRow" {
            let mut rows = vec![table_row(&block.text)];
            while blocks.peek().is_some_and(|next| next.kind == "tableRow") {
                rows.push(table_row(&blocks.next().expect("peeked table row").text));
            }
            output.push(Block::Table(Table::from_rows(rows, 0, TableKind::Data)));
        } else if block.kind == "listItem" {
            let mut items = vec![list_item(block)];
            while blocks.peek().is_some_and(|next| next.kind == "listItem") {
                items.push(list_item(blocks.next().expect("peeked list item")));
            }
            output.push(Block::List(List { marker: MarkerKind::Bullet, start: 1, items }));
        } else if let Some(block) = model_block(block) {
            output.push(block);
        }
    }
    output
}

fn table_row(text: &str) -> Vec<Cell> {
    text.split(" | ").map(|cell| Cell::from_inlines(vec![Inline::plain(cell.trim())])).collect()
}

fn list_item(block: StructuredBlock) -> ListItem {
    ListItem { blocks: model_block(block).into_iter().collect(), marker_label: None }
}

fn model_block(block: StructuredBlock) -> Option<Block> {
    let text = block.text.split_whitespace().collect::<Vec<_>>().join(" ");
    if text.is_empty() {
        return None;
    }
    let mut content = if block.spans.is_empty() {
        vec![Inline::plain(text)]
    } else {
        block
            .spans
            .into_iter()
            .map(|span| Inline::Text {
                text: span.text,
                style: Style {
                    bold: span.bold,
                    italic: span.italic,
                    strike: span.strikeout,
                    underline: span.underline,
                    code: false,
                },
            })
            .collect()
    };
    if block.kind == "heading" {
        for inline in &mut content {
            if let Inline::Text { style, .. } = inline {
                style.bold = false;
                style.italic = false;
            }
        }
    }
    Some(match block.kind.as_str() {
        "heading" => Block::heading(block.level.unwrap_or(1), content),
        _ => Block::Paragraph(content),
    })
}

fn map_error(e: PdfError) -> ConvertError {
    match e {
        PdfError::Encrypted => ConvertError::Encrypted,
        PdfError::Io(e) => ConvertError::Io(e),
        PdfError::NotAPdf(detail) => ConvertError::malformed(format!("not a PDF: {detail}")),
        PdfError::InvalidStructure => ConvertError::malformed("invalid PDF structure"),
        PdfError::Parse(detail) => ConvertError::malformed(detail),
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn pdf_enters_the_shared_document_model_before_markdown() {
        let bytes = include_bytes!("../../tests/fixtures/pdf/text.pdf");
        let document = parse(bytes).unwrap();
        assert!(!document.blocks.is_empty());
        let first = document.blocks.first().expect("PDF heading");
        assert!(matches!(first, Block::Heading { level: 1, .. }));
        let paragraph = document
            .blocks
            .iter()
            .find_map(|block| match block {
                Block::Paragraph(inlines)
                    if crate::model::inlines_to_plain_text(inlines)
                        .starts_with("Plain paragraph") =>
                {
                    Some(inlines)
                }
                _ => None,
            })
            .expect("styled PDF paragraph");
        assert!(paragraph.iter().any(|inline| matches!(
            inline,
            Inline::Text { style, .. } if style.bold
        )));
        assert!(paragraph.iter().any(|inline| matches!(
            inline,
            Inline::Text { style, .. } if style.italic
        )));
        assert!(paragraph.iter().any(|inline| matches!(
            inline,
            Inline::Text { style, .. } if style.strike
        )));
        let markdown = crate::render::markdown::document_to_markdown(&document);
        assert!(markdown.contains("Music clef"));
        assert!(markdown.contains("**bold**"));
        assert!(markdown.contains("*italic*"));
        assert!(markdown.contains("~~struck~~"));
        assert!(markdown.contains("<u>a sibling file</u>"));
    }
}
