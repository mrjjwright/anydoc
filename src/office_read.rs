//! Convenience projections used by Glinda's Word callers.

use crate::model::{Block, CellSlot, Inline, LinkTarget, inlines_to_plain_text};
use crate::{ConvertError, Format, to_document_with_source};

/// One Heading 1 section and the number of following blocks it owns.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct DocxSection {
    /// Heading text.
    pub title: String,
    /// Heading plus following blocks through the next Heading 1.
    pub block_count: u32,
}

/// One visible hyperlink in source order.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct DocumentHyperlink {
    /// Visible linked text.
    pub text: String,
    /// Resolved target.
    pub target: String,
}

/// Return Heading 1 sections using the same semantic parser as editing.
pub fn docx_sections(bytes: &[u8]) -> Result<Vec<DocxSection>, ConvertError> {
    let document = to_document_with_source(bytes, Format::Docx)?.document;
    let mut sections: Vec<DocxSection> = Vec::new();
    for block in document.blocks {
        if let Block::Heading { level: 1, content, .. } = &block {
            sections.push(DocxSection { title: inlines_to_plain_text(content), block_count: 1 });
        } else if let Some(section) = sections.last_mut() {
            section.block_count += 1;
        }
    }
    Ok(sections)
}

fn block_text(blocks: &[Block]) -> String {
    blocks
        .iter()
        .map(|block| match block {
            Block::Heading { content, .. } | Block::Paragraph(content) => {
                inlines_to_plain_text(content)
            }
            Block::CodeBlock { text, .. } => text.clone(),
            Block::BlockQuote(children) => block_text(children),
            _ => String::new(),
        })
        .collect::<Vec<_>>()
        .join("\n")
}

/// Return every DOCX table as a rectangular visible-text matrix.
pub fn docx_tables(bytes: &[u8]) -> Result<Vec<Vec<Vec<String>>>, ConvertError> {
    let document = to_document_with_source(bytes, Format::Docx)?.document;
    Ok(document
        .blocks
        .into_iter()
        .filter_map(|block| match block {
            Block::Table(table) => Some(
                table
                    .grid
                    .into_iter()
                    .map(|row| {
                        row.into_iter()
                            .map(|slot| match slot {
                                CellSlot::Origin(cell) => block_text(&cell.blocks),
                                CellSlot::Covered { .. } => String::new(),
                            })
                            .collect()
                    })
                    .collect(),
            ),
            _ => None,
        })
        .collect())
}

fn collect_links(inlines: &[Inline], links: &mut Vec<DocumentHyperlink>) {
    for inline in inlines {
        if let Inline::Link { content, target } = inline {
            let target = match target {
                LinkTarget::External(value)
                | LinkTarget::Relative(value)
                | LinkTarget::Anchor(value) => value.clone(),
            };
            links.push(DocumentHyperlink { text: inlines_to_plain_text(content), target });
            collect_links(content, links);
        }
    }
}

fn links_in_blocks(blocks: &[Block], links: &mut Vec<DocumentHyperlink>) {
    for block in blocks {
        match block {
            Block::Heading { content, .. } | Block::Paragraph(content) => {
                collect_links(content, links)
            }
            Block::BlockQuote(children) => links_in_blocks(children, links),
            Block::Table(table) => {
                for row in &table.grid {
                    for slot in row {
                        if let CellSlot::Origin(cell) = slot {
                            links_in_blocks(&cell.blocks, links);
                        }
                    }
                }
            }
            _ => {}
        }
    }
}

/// Return visible DOCX hyperlinks and their resolved targets.
pub fn docx_hyperlinks(bytes: &[u8]) -> Result<Vec<DocumentHyperlink>, ConvertError> {
    let document = to_document_with_source(bytes, Format::Docx)?.document;
    let mut links = Vec::new();
    links_in_blocks(&document.blocks, &mut links);
    Ok(links)
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::office_create::{DocxCreateBlock, docx_create};

    #[test]
    fn projects_heading_sections_and_tables() {
        let bytes = docx_create(&[
            DocxCreateBlock::Heading { level: 1, text: "First".into() },
            DocxCreateBlock::Paragraph("Body".into()),
            DocxCreateBlock::Table(vec![vec!["A".into(), "B".into()]]),
            DocxCreateBlock::Heading { level: 1, text: "Second".into() },
        ])
        .unwrap();
        assert_eq!(
            docx_sections(&bytes).unwrap(),
            vec![
                DocxSection { title: "First".into(), block_count: 3 },
                DocxSection { title: "Second".into(), block_count: 1 }
            ]
        );
        assert_eq!(docx_tables(&bytes).unwrap()[0][0], ["A", "B"]);
    }
}
