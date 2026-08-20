//! Convenience projections used by Glinda's Word callers.

use crate::model::{
    Block, CellSlot, Inline, LinkTarget, SourceNodeKind, inlines_to_plain_text,
};
use crate::package::Package;
use crate::package::xml::ns;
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

/// Counted package facts Glinda needs without leaking Word XML.
#[derive(Debug, Clone, PartialEq, Eq, Default)]
pub struct DocxPackageInspect {
    /// Native paragraphs retained by [`crate::to_document_with_source`].
    pub paragraphs: u32,
    /// Visible hyperlinks in the normalized document.
    pub hyperlinks: u32,
    /// `w:ins`, `w:del`, `w:moveFrom` and `w:moveTo` markers.
    pub tracked_changes: u32,
    /// `w:comment` entries in comments.xml.
    pub comments: u32,
    /// Runs whose `w:rPr` contains `w:vanish`.
    pub hidden_runs: u32,
}

/// Inspect DOCX paragraphs, hyperlinks, revisions, comments and hidden runs.
pub fn docx_inspect_package(bytes: &[u8]) -> Result<DocxPackageInspect, ConvertError> {
    let parsed = to_document_with_source(bytes, Format::Docx)?;
    let paragraphs = parsed
        .source
        .nodes
        .iter()
        .filter(|node| node.locator.kind == SourceNodeKind::Paragraph)
        .count() as u32;
    let mut links = Vec::new();
    links_in_blocks(&parsed.document.blocks, &mut links);
    let mut pkg = Package::open(bytes).map_err(|error| {
        crate::package::archive::probe_ole(bytes).unwrap_or(error)
    })?;
    let document = pkg.required_xml_part("word/document.xml")?;
    let tracked_changes = [
        document.descendants(ns::W, "ins").count(),
        document.descendants(ns::W, "del").count(),
        document.descendants(ns::W, "moveFrom").count(),
        document.descendants(ns::W, "moveTo").count(),
    ]
    .into_iter()
    .sum::<usize>() as u32;
    let hidden_runs = document
        .descendants(ns::W, "r")
        .filter(|run| run.find(ns::W, "rPr").and_then(|pr| pr.find(ns::W, "vanish")).is_some())
        .count() as u32;
    let comments = pkg
        .optional_xml_part("word/comments.xml")?
        .map(|tree| tree.descendants(ns::W, "comment").count() as u32)
        .unwrap_or(0);
    Ok(DocxPackageInspect {
        paragraphs,
        hyperlinks: links.len() as u32,
        tracked_changes,
        comments,
        hidden_runs,
    })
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

    #[test]
    fn inspect_package_counts_paragraphs_from_created_docx() {
        let bytes = docx_create(&[
            DocxCreateBlock::Paragraph("One".into()),
            DocxCreateBlock::Paragraph("Two".into()),
        ])
        .unwrap();
        let facts = docx_inspect_package(&bytes).unwrap();
        assert_eq!(facts.paragraphs, 2);
        assert_eq!(facts.hyperlinks, 0);
        assert_eq!(facts.tracked_changes, 0);
        assert_eq!(facts.comments, 0);
        assert_eq!(facts.hidden_runs, 0);
        to_document_with_source(&bytes, Format::Docx).unwrap();
    }

    #[test]
    fn inspect_package_counts_revisions_comments_and_hidden_runs() {
        const W: &str = r#"xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main""#;
        let document = format!(
            r#"<w:document {W}><w:body>
            <w:p><w:r><w:t>visible</w:t></w:r>
            <w:r><w:rPr><w:vanish/></w:rPr><w:t>secret</w:t></w:r>
            <w:ins w:id="1"><w:r><w:t>added</w:t></w:r></w:ins>
            <w:del w:id="2"><w:r><w:delText>gone</w:delText></w:r></w:del>
            </w:p></w:body></w:document>"#
        );
        let comments = format!(
            r#"<w:comments {W}><w:comment w:id="1"><w:p><w:r><w:t>note</w:t></w:r></w:p></w:comment></w:comments>"#
        );
        let mut writer = zip::ZipWriter::new(std::io::Cursor::new(Vec::new()));
        let opts = zip::write::SimpleFileOptions::default();
        for (name, body) in [
            ("word/document.xml", document.as_str()),
            ("word/comments.xml", comments.as_str()),
        ] {
            writer.start_file(name, opts).unwrap();
            std::io::Write::write_all(&mut writer, body.as_bytes()).unwrap();
        }
        let bytes = writer.finish().unwrap().into_inner();
        let facts = docx_inspect_package(&bytes).unwrap();
        assert_eq!(facts.paragraphs, 1);
        assert_eq!(facts.tracked_changes, 2);
        assert_eq!(facts.comments, 1);
        assert_eq!(facts.hidden_runs, 1);
    }

    #[test]
    fn inspect_package_rejects_malformed_bytes() {
        assert!(docx_inspect_package(b"not-a-docx").is_err());
    }
}
