//! OOXML WordprocessingML (.docx / .docm).
//!
//! Resolution pipeline: package parts -> style/numbering models ->
//! spec-order property resolution -> document model.

mod content;
pub(crate) mod edit;
mod numbering;
mod styles;

use crate::error::ConvertError;
use crate::model::{Document, DocumentWithSource, Note, NoteKind};
use crate::package::Package;
use crate::package::relationships::{Relationships, read_rels, rel_type, rels_part_for};
use crate::package::xml::ns;
use crate::shared::assets::AssetSink;
use content::{Ctx, DocxSource};
use numbering::Counters;
use std::cell::RefCell;

pub fn parse(bytes: &[u8]) -> Result<Document, ConvertError> {
    Ok(parse_with_source(bytes)?.document)
}

/// Markup facts no normalized document carries: revision markers, hidden
/// runs and comment entries. Counted during the parse the conversion already
/// does, so a caller never opens or parses the package a second time.
#[derive(Debug, Clone, Copy, Default, PartialEq, Eq)]
pub struct RawCounts {
    /// `w:ins`, `w:del`, `w:moveFrom` and `w:moveTo` markers in the main part.
    pub tracked_changes: u32,
    /// Runs in the main part whose `w:rPr` contains `w:vanish`.
    pub hidden_runs: u32,
    /// `w:comment` entries in the related comments part.
    pub comments: u32,
}

/// Whether a run carries `w:vanish`: hidden from the reading flow.
fn is_hidden_run(run: &crate::package::xml::Element) -> bool {
    run.find(ns::W, "rPr").and_then(|pr| pr.find(ns::W, "vanish")).is_some()
}

/// Parse DOCX content and retain paragraph and run source identities.
pub fn parse_with_source(bytes: &[u8]) -> Result<DocumentWithSource, ConvertError> {
    parse_inner(bytes, false).map(|(document, _)| document)
}

/// [`parse_with_source`] plus the raw markup counters, from the same parse.
pub fn parse_with_counts(bytes: &[u8]) -> Result<(DocumentWithSource, RawCounts), ConvertError> {
    parse_inner(bytes, true)
}

fn parse_inner(
    bytes: &[u8],
    wants_counts: bool,
) -> Result<(DocumentWithSource, RawCounts), ConvertError> {
    let mut counts = RawCounts::default();
    let pkg = match Package::open(bytes) {
        Ok(p) => p,
        Err(e) => return Err(crate::package::archive::probe_ole(bytes).unwrap_or(e)),
    };
    let pkg = RefCell::new(pkg);

    // OPC part discovery: the main part comes from the package-level
    // officeDocument relationship; its own parts (styles, numbering, notes)
    // from the main part's typed relationships. Conventional paths are the
    // fallback for packages with missing or unusable rels.
    let root_rels = read_rels(&mut pkg.borrow_mut(), "_rels/.rels")?;
    let main_part = root_rels
        .first_of_type(rel_type::OFFICE_DOCUMENT)
        .and_then(|rel| crate::package::path::resolve("", &rel.target).ok())
        .map(|t| t.path)
        .unwrap_or_else(|| "word/document.xml".to_string());
    let doc_rels = read_rels(&mut pkg.borrow_mut(), &rels_part_for(&main_part))?;

    let styles_part = typed_part_path(&doc_rels, &main_part, rel_type::STYLES, "styles.xml");
    let styles_tree = pkg.borrow_mut().optional_xml_part(&styles_part)?;
    let styles =
        styles::Styles::parse_opt(styles_tree.as_ref().and_then(|t| t.find(ns::W, "styles")));

    let numbering_part =
        typed_part_path(&doc_rels, &main_part, rel_type::NUMBERING, "numbering.xml");
    let numbering_tree = pkg.borrow_mut().optional_xml_part(&numbering_part)?;
    let numbering = match numbering_tree.as_ref().and_then(|t| t.find(ns::W, "numbering")) {
        Some(root) => numbering::parse(root, &|style_id| styles.direct_num_id(style_id))?,
        None => Default::default(),
    };

    let doc_tree = pkg.borrow_mut().required_xml_part(&main_part)?;
    if wants_counts {
        // One walk answers every markup counter: five separate descendant
        // scans of the same tree cost five times as much.
        for elem in doc_tree.descendant_elems() {
            if elem.ns.as_deref() != Some(ns::W) {
                continue;
            }
            match elem.local.as_str() {
                "ins" | "del" | "moveFrom" | "moveTo" => counts.tracked_changes += 1,
                "r" if is_hidden_run(elem) => counts.hidden_runs += 1,
                _ => {}
            }
        }
    }
    let body = doc_tree
        .find(ns::W, "document")
        .and_then(|d| d.find(ns::W, "body"))
        .ok_or_else(|| ConvertError::malformed_part(main_part.clone(), "no document body"))?;

    let counters = RefCell::new(Counters::default());
    let assets = RefCell::new(AssetSink::new());
    let source = RefCell::new(DocxSource::default());

    if let Some(root) = styles_tree.as_ref().and_then(|tree| tree.find(ns::W, "styles")) {
        for (index, style) in root.find_all(ns::W, "style").enumerate() {
            source.borrow_mut().native(
                &styles_part,
                crate::model::SourceNodeKind::Style,
                style.attr(ns::W, "styleId").map(str::to_string),
                vec![index as u32],
                content::native_element(style),
            );
        }
    }
    if let Some(root) = numbering_tree.as_ref().and_then(|tree| tree.find(ns::W, "numbering")) {
        source.borrow_mut().native(
            &numbering_part,
            crate::model::SourceNodeKind::PackagePart,
            None,
            Vec::new(),
            content::native_element(root),
        );
    }
    let theme_part = typed_part_path(
        &doc_rels,
        &main_part,
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme",
        "theme/theme1.xml",
    );
    if let Some(tree) = pkg.borrow_mut().optional_xml_part(&theme_part)?
        && let Some(root) = tree.child_elems().next()
    {
        source.borrow_mut().native(
            &theme_part,
            crate::model::SourceNodeKind::PackagePart,
            None,
            Vec::new(),
            content::native_element(root),
        );
    }
    for (index, section) in body.find_all(ns::W, "sectPr").enumerate() {
        source.borrow_mut().native(
            &main_part,
            crate::model::SourceNodeKind::SectionProperties,
            None,
            vec![index as u32],
            content::native_element(section),
        );
    }
    let comments_part = typed_part_path(
        &doc_rels,
        &main_part,
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments",
        "comments.xml",
    );
    if let Some(tree) = pkg.borrow_mut().optional_xml_part(&comments_part)?
        && let Some(root) = tree.find(ns::W, "comments")
    {
        if wants_counts {
            counts.comments = root.descendants(ns::W, "comment").count() as u32;
        }
        source.borrow_mut().native(
            &comments_part,
            crate::model::SourceNodeKind::PackagePart,
            None,
            Vec::new(),
            content::native_element(root),
        );
        source.borrow_mut().package_loss(
            &comments_part,
            crate::model::SourceLossKind::Skipped,
            "word comments",
        );
    }

    let footnotes_part =
        typed_part_path(&doc_rels, &main_part, rel_type::FOOTNOTES, "footnotes.xml");
    let endnotes_part = typed_part_path(&doc_rels, &main_part, rel_type::ENDNOTES, "endnotes.xml");

    let ctx = Ctx {
        pkg: &pkg,
        rels: doc_rels,
        base_part: main_part,
        styles: &styles,
        numbering: &numbering,
        counters: &counters,
        assets: &assets,
        source: &source,
    };
    source.borrow_mut().number_paragraphs(body);
    let blocks = content::parse_blocks(body, &ctx)?;

    // Headers and footers are not part of the normalized reading flow, but
    // Glinda addresses their paragraphs. Walk every related part so the same
    // paragraph, run, table and image evidence is available without mixing
    // repeated page furniture into the document's Markdown.
    let mut header_footer_parts: Vec<String> = ctx
        .rels
        .iter()
        .filter(|(_, relationship)| {
            relationship.mode == crate::package::relationships::TargetMode::Internal
                && matches!(relationship.rel_type.as_str(), rel_type::HEADER | rel_type::FOOTER)
        })
        .filter_map(|(_, relationship)| {
            crate::package::path::resolve(&ctx.base_part, &relationship.target)
                .ok()
                .map(|target| target.path)
        })
        .collect();
    header_footer_parts.sort();
    header_footer_parts.dedup();
    for part in header_footer_parts {
        let Some(tree) = pkg.borrow_mut().optional_xml_part(&part)? else {
            continue;
        };
        let Some(root) = tree.find(ns::W, "hdr").or_else(|| tree.find(ns::W, "ftr")) else {
            continue;
        };
        let relationships = read_rels(&mut pkg.borrow_mut(), &rels_part_for(&part))?;
        let part_ctx = ctx.for_part(relationships, part);
        source.borrow_mut().number_paragraphs(root);
        let _ = content::parse_blocks(root, &part_ctx)?;
    }

    let mut notes = Vec::new();
    for (part, root_name, elem_name, prefix, kind) in [
        (footnotes_part, "footnotes", "footnote", "fn", NoteKind::Footnote),
        (endnotes_part, "endnotes", "endnote", "en", NoteKind::Endnote),
    ] {
        let Some(tree) = pkg.borrow_mut().optional_xml_part(&part)? else {
            continue;
        };
        let Some(root) = tree.find(ns::W, root_name) else {
            continue;
        };
        let note_rels = read_rels(&mut pkg.borrow_mut(), &rels_part_for(&part))?;
        let note_ctx = ctx.for_part(note_rels, part);
        source.borrow_mut().number_paragraphs(root);
        for note in root.find_all(ns::W, elem_name) {
            if matches!(
                note.attr(ns::W, "type"),
                Some("separator") | Some("continuationSeparator") | Some("continuationNotice")
            ) {
                continue;
            }
            let Some(id) = note.attr(ns::W, "id") else { continue };
            notes.push(Note {
                id: format!("{prefix}{id}"),
                kind,
                blocks: content::parse_blocks(note, &note_ctx)?,
            });
        }
    }

    let assets = std::mem::take(&mut assets.borrow_mut().assets);
    let source = std::mem::take(&mut source.borrow_mut().map);
    Ok((DocumentWithSource { document: Document { blocks, notes, assets }, source }, counts))
}

pub fn no_op(bytes: &[u8]) -> Result<Vec<u8>, ConvertError> {
    edit::no_op(bytes)
}

pub fn replace_run_text(
    bytes: &[u8],
    locator: &crate::model::SourceLocator,
    replacement: &str,
) -> Result<Vec<u8>, ConvertError> {
    edit::replace_run_text(bytes, locator, replacement)
}

pub fn parse_canonical_runs(
    marked: &str,
    run_count: usize,
) -> Result<Vec<(usize, String)>, ConvertError> {
    edit::parse_canonical_runs(marked, run_count)
}

pub fn replace_paragraph_marked(
    bytes: &[u8],
    locator: &crate::model::SourceLocator,
    marked: &str,
) -> Result<Vec<u8>, ConvertError> {
    edit::replace_paragraph_marked(bytes, locator, marked)
}

pub fn track_paragraph_replacement(
    bytes: &[u8],
    locator: &crate::model::SourceLocator,
    original: &str,
    replacement: &str,
    author: &str,
    date: &str,
) -> Result<Vec<u8>, ConvertError> {
    edit::track_paragraph_replacement(bytes, locator, original, replacement, author, date)
}

pub fn accept_all_tracked_changes(bytes: &[u8]) -> Result<Vec<u8>, ConvertError> {
    edit::accept_all_tracked_changes(bytes)
}

pub fn reject_all_tracked_changes(bytes: &[u8]) -> Result<Vec<u8>, ConvertError> {
    edit::reject_all_tracked_changes(bytes)
}

pub fn delete_paragraph(
    bytes: &[u8],
    locator: &crate::model::SourceLocator,
) -> Result<Vec<u8>, ConvertError> {
    edit::delete_paragraph(bytes, locator)
}

pub fn delete_section(
    bytes: &[u8],
    locator: &crate::model::SourceLocator,
    heading_style: &str,
) -> Result<Vec<u8>, ConvertError> {
    edit::delete_section(bytes, locator, heading_style)
}

pub fn delete_between(
    bytes: &[u8],
    locator: &crate::model::SourceLocator,
    end_texts: &[String],
    boundary_heading_style: &str,
) -> Result<Vec<u8>, ConvertError> {
    edit::delete_between(bytes, locator, end_texts, boundary_heading_style)
}

pub fn set_paragraph_level(
    bytes: &[u8],
    locator: &crate::model::SourceLocator,
    level: u32,
) -> Result<Vec<u8>, ConvertError> {
    edit::set_paragraph_level(bytes, locator, level)
}

pub fn insert_paragraph_after(
    bytes: &[u8],
    locator: &crate::model::SourceLocator,
    para_id: &str,
    text: &str,
) -> Result<Vec<u8>, ConvertError> {
    edit::insert_paragraph_after(bytes, locator, para_id, text)
}

pub fn replace_image(
    bytes: &[u8],
    locator: &crate::model::SourceLocator,
    replacement: &[u8],
) -> Result<Vec<u8>, ConvertError> {
    edit::replace_image(bytes, locator, replacement)
}

pub fn fill_table_row_cells(
    bytes: &[u8],
    locator: &crate::model::SourceLocator,
    cells: &[Option<String>],
) -> Result<Vec<u8>, ConvertError> {
    edit::fill_table_row_cells(bytes, locator, cells)
}

pub fn expand_table_row_group(
    bytes: &[u8],
    locator: &crate::model::SourceLocator,
    member_rows: &[u32],
    rows: &[Vec<Option<String>>],
    para_ids: &[String],
) -> Result<Vec<u8>, ConvertError> {
    edit::expand_table_row_group(bytes, locator, member_rows, rows, para_ids)
}

pub fn expand_paragraph_group(
    bytes: &[u8],
    members: &[crate::model::SourceLocator],
    values: &[(String, String)],
) -> Result<Vec<u8>, ConvertError> {
    edit::expand_paragraph_group(bytes, members, values)
}

/// Replace one reader-addressed image-and-caption template with supplied pairs.
/// Each item owns its image bytes and caption. `para_ids` is image-then-caption
/// source order and must contain 2 fresh IDs per item.
pub fn expand_image_caption_pairs(
    bytes: &[u8],
    caption: &crate::model::SourceLocator,
    items: &[(Vec<u8>, String)],
    para_ids: &[String],
) -> Result<Vec<u8>, ConvertError> {
    edit::expand_image_caption_pairs(bytes, caption, items, para_ids)
}

pub fn normalize_fragmented_header(bytes: &[u8]) -> Result<(Vec<u8>, bool, usize), ConvertError> {
    edit::normalize_fragmented_header(bytes)
}

pub fn split_images_into_pages(bytes: &[u8]) -> Result<(Vec<u8>, bool, usize), ConvertError> {
    edit::split_images_into_pages(bytes)
}

pub fn fit_images(bytes: &[u8], width_emu: u64) -> Result<(Vec<u8>, usize), ConvertError> {
    edit::fit_images(bytes, width_emu)
}

/// Path of a typed related part, resolved against the main part; falls back
/// to the conventional sibling name when the relationship is absent.
fn typed_part_path(rels: &Relationships, base: &str, rel_type: &str, fallback: &str) -> String {
    let reference = rels.first_of_type(rel_type).map(|rel| rel.target.as_str()).unwrap_or(fallback);
    match crate::package::path::resolve(base, reference) {
        Ok(target) => target.path,
        Err(e) => {
            log::warn!("skipping unresolvable related-part target {reference:?}: {e}");
            crate::package::path::resolve(base, fallback)
                .map(|t| t.path)
                .unwrap_or_else(|_| fallback.to_string())
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::model::{
        Block, ImageSource, Inline, NormalizedTextRole, ProjectionOrigin, SourceLossKind,
        SourceMetadata, SourceNodeKind, SyntheticTextKind,
    };
    use std::io::{Cursor, Write};

    fn docx_parts(parts: &[(&str, &str)]) -> Vec<u8> {
        let mut w = zip::ZipWriter::new(Cursor::new(Vec::new()));
        let opts = zip::write::SimpleFileOptions::default();
        for (name, body) in parts {
            w.start_file(*name, opts).unwrap();
            w.write_all(body.as_bytes()).unwrap();
        }
        w.finish().unwrap().into_inner()
    }

    fn docx(document: &str, rels: &str) -> Vec<u8> {
        docx_parts(&[("word/document.xml", document), ("word/_rels/document.xml.rels", rels)])
    }

    const W: &str = r#"xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main""#;

    #[test]
    fn native_evidence_retains_docx_paragraph_and_run_identity() {
        let document = format!(
            r#"<w:document {W}
                xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml">
                <w:body>
                    <w:p w14:paraId="00ABC123">
                        <w:r><w:t>first</w:t></w:r>
                        <w:r><w:tab/><w:t>second</w:t></w:r>
                    </w:p>
                    <w:p><w:r><w:t>third</w:t></w:r></w:p>
                </w:body>
            </w:document>"#
        );
        let parsed = parse_with_source(&docx_parts(&[("word/document.xml", &document)])).unwrap();
        let nodes = &parsed.source.nodes;

        assert_eq!(nodes.len(), 5);
        assert_eq!(nodes[0].locator.kind, SourceNodeKind::Paragraph);
        assert_eq!(nodes[0].locator.part, "word/document.xml");
        assert_eq!(nodes[0].locator.native_id.as_deref(), Some("00ABC123"));
        assert_eq!(nodes[0].locator.path, [0]);

        assert_eq!(nodes[1].locator.kind, SourceNodeKind::Run);
        assert_eq!(nodes[1].locator.path, [0, 0]);
        assert_eq!(nodes[1].text.as_deref(), Some("first"));
        assert_eq!(nodes[2].locator.path, [0, 1]);
        assert_eq!(nodes[2].text.as_deref(), Some("\tsecond"));

        assert_eq!(nodes[3].locator.kind, SourceNodeKind::Paragraph);
        assert_eq!(nodes[3].locator.native_id, None);
        assert_eq!(nodes[3].locator.path, [1]);
        assert_eq!(nodes[4].locator.path, [1, 0]);
        assert_eq!(nodes[4].text.as_deref(), Some("third"));
    }

    #[test]
    fn native_evidence_is_deterministic_and_scoped_to_each_part() {
        let document = format!(
            r#"<w:document {W}><w:body>
                <w:p><w:r><w:t>body</w:t></w:r></w:p>
            </w:body></w:document>"#
        );
        let footnotes = format!(
            r#"<w:footnotes {W}>
                <w:footnote w:id="1"><w:p><w:r><w:t>note</w:t></w:r></w:p></w:footnote>
            </w:footnotes>"#
        );
        let bytes =
            docx_parts(&[("word/document.xml", &document), ("word/footnotes.xml", &footnotes)]);
        let first = parse_with_source(&bytes).unwrap();
        let second = parse_with_source(&bytes).unwrap();
        let first_locators: Vec<_> =
            first.source.nodes.iter().map(|node| node.locator.clone()).collect();
        let second_locators: Vec<_> =
            second.source.nodes.iter().map(|node| node.locator.clone()).collect();

        assert_eq!(first_locators, second_locators);
        assert_eq!(first_locators[0].part, "word/document.xml");
        assert_eq!(first_locators[0].path, [0]);
        assert_eq!(first_locators[2].part, "word/footnotes.xml");
        assert_eq!(first_locators[2].path, [0]);
        assert_eq!(first.source.nodes[3].text.as_deref(), Some("note"));
    }

    #[test]
    fn header_and_footer_content_is_native_evidence_not_reading_flow() {
        let document = format!(
            r#"<w:document {W}><w:body><w:p><w:r><w:t>body</w:t></w:r></w:p></w:body></w:document>"#
        );
        let relationships = r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
            <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer" Target="footer9.xml"/>
            <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="customHeader.xml"/>
        </Relationships>"#;
        let header = format!(r#"<w:hdr {W}><w:p><w:r><w:t>header</w:t></w:r></w:p></w:hdr>"#);
        let footer = format!(r#"<w:ftr {W}><w:p><w:r><w:t>footer</w:t></w:r></w:p></w:ftr>"#);
        let bytes = docx_parts(&[
            ("word/document.xml", &document),
            ("word/_rels/document.xml.rels", relationships),
            ("word/customHeader.xml", &header),
            ("word/footer9.xml", &footer),
        ]);
        let parsed = parse_with_source(&bytes).unwrap();
        assert_eq!(crate::to_markdown_bytes(&bytes, crate::Format::Docx).unwrap(), "body\n");
        for (part, text) in [("word/customHeader.xml", "header"), ("word/footer9.xml", "footer")] {
            assert!(parsed.source.nodes.iter().any(|node| {
                node.locator.part == part
                    && node.locator.kind == SourceNodeKind::Run
                    && node.text.as_deref() == Some(text)
            }));
        }
    }

    #[test]
    fn package_structures_and_unknown_blocks_are_explicit_source_evidence() {
        let document = format!(
            r#"<w:document {W}><w:body>
            <w:p><w:r><w:t>body</w:t></w:r></w:p>
            <w:customBlock w:val="keep"/><w:sectPr><w:pgSz w:w="12240"/></w:sectPr>
        </w:body></w:document>"#
        );
        let styles = format!(
            r#"<w:styles {W}><w:style w:type="paragraph" w:styleId="Child"><w:basedOn w:val="Parent"/></w:style></w:styles>"#
        );
        let numbering =
            format!(r#"<w:numbering {W}><w:abstractNum w:abstractNumId="1"/></w:numbering>"#);
        let comments = format!(
            r#"<w:comments {W}><w:comment w:id="1" w:author="A"><w:p><w:r><w:t>note</w:t></w:r></w:p></w:comment></w:comments>"#
        );
        let bytes = docx_parts(&[
            ("word/document.xml", &document),
            ("word/styles.xml", &styles),
            ("word/numbering.xml", &numbering),
            ("word/comments.xml", &comments),
        ]);
        let parsed = parse_with_source(&bytes).unwrap();
        for (kind, part) in [
            (SourceNodeKind::Style, "word/styles.xml"),
            (SourceNodeKind::PackagePart, "word/numbering.xml"),
            (SourceNodeKind::PackagePart, "word/comments.xml"),
            (SourceNodeKind::SectionProperties, "word/document.xml"),
            (SourceNodeKind::Unknown, "word/document.xml"),
        ] {
            assert!(
                parsed
                    .source
                    .nodes
                    .iter()
                    .any(|node| node.locator.kind == kind && node.locator.part == part),
                "missing {kind:?} at {part}"
            );
        }
        assert!(parsed.source.losses.iter().any(|loss| loss.feature == "word comments"));
        assert!(parsed.source.losses.iter().any(|loss| loss.feature == "w:customBlock"));
    }

    #[test]
    fn normalized_text_maps_split_and_merged_runs_to_native_runs() {
        let document = format!(
            r#"<w:document {W}><w:body><w:p>
                <w:r><w:t>one</w:t></w:r>
                <w:r><w:t>two</w:t></w:r>
                <w:r><w:rPr><w:b/></w:rPr><w:t>three</w:t></w:r>
            </w:p></w:body></w:document>"#
        );
        let parsed = parse_with_source(&docx_parts(&[("word/document.xml", &document)])).unwrap();
        let projections = &parsed.source.projections;

        assert_eq!(projections.len(), 3);
        assert_eq!((projections[0].target.start, projections[0].target.end), (0, 3));
        assert_eq!((projections[1].target.start, projections[1].target.end), (3, 6));
        assert_eq!((projections[2].target.start, projections[2].target.end), (6, 11));
        for (index, projection) in projections.iter().enumerate() {
            assert_eq!(projection.target.role, NormalizedTextRole::Content);
            let ProjectionOrigin::Direct { source } = &projection.origin else {
                panic!("expected direct projection: {projection:?}");
            };
            assert_eq!(source.path, [0, index as u32]);
        }
    }

    #[test]
    fn normalized_text_mapping_preserves_run_edge_whitespace_tabs_and_breaks() {
        let document = format!(
            r#"<w:document {W}><w:body><w:p>
                <w:r><w:t>  trim  </w:t></w:r>
                <w:r><w:tab/><w:t xml:space="preserve"> kept </w:t><w:br/></w:r>
            </w:p></w:body></w:document>"#
        );
        let parsed = parse_with_source(&docx_parts(&[("word/document.xml", &document)])).unwrap();
        let projections = &parsed.source.projections;

        assert_eq!(projections.len(), 4);
        assert_eq!(
            projections.iter().map(|p| (p.target.start, p.target.end)).collect::<Vec<_>>(),
            [(0, 8), (8, 9), (9, 15), (15, 16)]
        );
        assert_eq!(parsed.source.nodes[1].text.as_deref(), Some("  trim  "));
        assert_eq!(parsed.source.nodes[2].text.as_deref(), Some("\t kept \n"));
    }

    #[test]
    fn checkbox_content_controls_keep_their_native_state() {
        let document = format!(
            r#"<w:document {W} xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"><w:body><w:p>
                <w:sdt><w:sdtPr><w14:checkbox><w14:checked w14:val="1"/></w14:checkbox></w:sdtPr><w:sdtContent><w:r><w:t>☒</w:t></w:r></w:sdtContent></w:sdt>
                <w:r><w:t> Accepted</w:t></w:r>
            </w:p><w:p>
                <w:sdt><w:sdtPr><w14:checkbox><w14:checked w14:val="0"/></w14:checkbox></w:sdtPr><w:sdtContent><w:r><w:t>☐</w:t></w:r></w:sdtContent></w:sdt>
                <w:r><w:t> Declined</w:t></w:r>
            </w:p></w:body></w:document>"#
        );
        let bytes = docx_parts(&[("word/document.xml", &document)]);
        let parsed = parse_with_source(&bytes).unwrap();
        let text: Vec<_> = parsed
            .document
            .blocks
            .iter()
            .map(|block| match block {
                Block::Paragraph(content) => crate::model::inlines_to_plain_text(content),
                other => panic!("expected paragraph, got {other:?}"),
            })
            .collect();

        assert_eq!(text, ["[x] Accepted", "[ ] Declined"]);
        assert_eq!(
            crate::to_markdown_bytes(&bytes, crate::Format::Docx).unwrap(),
            "[x] Accepted\n\n[ ] Declined\n"
        );
        let paragraph_text: Vec<_> = parsed
            .source
            .nodes
            .iter()
            .filter(|node| node.locator.kind == SourceNodeKind::Paragraph)
            .map(|node| node.text.as_deref().unwrap_or(""))
            .collect();
        assert_eq!(paragraph_text, ["[x] Accepted", "[ ] Declined"]);
    }

    #[test]
    fn list_labels_are_explicitly_synthetic_and_separate_from_content() {
        let document = format!(
            r#"<w:document {W}><w:body><w:p>
                <w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr>
                <w:r><w:t>item</w:t></w:r>
            </w:p></w:body></w:document>"#
        );
        let numbering = format!(
            r#"<w:numbering {W}>
                <w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0">
                    <w:start w:val="1"/><w:numFmt w:val="decimal"/>
                    <w:lvlText w:val="%1."/>
                </w:lvl></w:abstractNum>
                <w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>
            </w:numbering>"#
        );
        let parsed = parse_with_source(&docx_parts(&[
            ("word/document.xml", &document),
            ("word/numbering.xml", &numbering),
        ]))
        .unwrap();
        let projections = &parsed.source.projections;

        assert_eq!(projections.len(), 2);
        assert_eq!(projections[0].target.role, NormalizedTextRole::ListLabel);
        assert_eq!((projections[0].target.start, projections[0].target.end), (0, 2));
        assert_eq!(
            projections[0].origin,
            ProjectionOrigin::Synthetic { kind: SyntheticTextKind::ListLabel }
        );
        assert_eq!(projections[1].target.role, NormalizedTextRole::Content);
        assert_eq!((projections[1].target.start, projections[1].target.end), (0, 4));
    }

    #[test]
    fn complete_native_properties_and_loss_ledger_are_retained() {
        let document = format!(
            r#"<w:document {W}><w:body><w:p>
                <w:pPr><w:keepNext/><w:spacing w:before="120" w:after="80"/>
                    <w:unknownParagraphProperty w:val="keep"/></w:pPr>
                <w:commentRangeStart w:id="7"/>
                <w:ins w:id="8"><w:r><w:rPr><w:rFonts w:ascii="Aptos"/><w:b/>
                    <w:color w:val="ABCDEF"/><w:lang w:val="fr-FR"/>
                    <w:unknownRunProperty w:val="keep"/></w:rPr><w:t>inserted</w:t></w:r></w:ins>
                <w:del w:id="9"><w:r><w:delText>deleted</w:delText></w:r></w:del>
                <w:fldSimple w:instr="DATE"><w:r><w:t>field</w:t></w:r></w:fldSimple>
                <w:sdt><w:sdtPr><w:tag w:val="control"/></w:sdtPr><w:sdtContent>
                    <w:r><w:t>controlled</w:t></w:r></w:sdtContent></w:sdt>
                <w:unknownWrapper><w:r><w:t>hidden</w:t></w:r></w:unknownWrapper>
                <w:commentRangeEnd w:id="7"/>
            </w:p></w:body></w:document>"#
        );
        let parsed = parse_with_source(&docx_parts(&[("word/document.xml", &document)])).unwrap();

        let paragraph = &parsed.source.nodes[0];
        let Some(SourceMetadata::DocxParagraph { properties: Some(properties) }) =
            &paragraph.metadata
        else {
            panic!("missing paragraph properties")
        };
        assert_eq!(properties.name, "pPr");
        assert!(format!("{properties:?}").contains("unknownParagraphProperty"));

        let run = parsed
            .source
            .nodes
            .iter()
            .find(|node| node.text.as_deref() == Some("inserted"))
            .unwrap();
        let Some(SourceMetadata::DocxRun { properties: Some(properties), .. }) = &run.metadata
        else {
            panic!("missing run properties")
        };
        let retained = format!("{properties:?}");
        for name in ["rFonts", "b", "color", "lang", "unknownRunProperty"] {
            assert!(retained.contains(name), "missing {name}: {retained}");
        }

        for (kind, feature) in [
            (SourceLossKind::Skipped, "w:commentRangeStart"),
            (SourceLossKind::Flattened, "w:ins"),
            (SourceLossKind::Skipped, "w:del"),
            (SourceLossKind::Flattened, "w:fldSimple"),
            (SourceLossKind::Flattened, "w:sdt"),
            (SourceLossKind::Skipped, "w:unknownWrapper"),
            (SourceLossKind::Skipped, "w:commentRangeEnd"),
        ] {
            assert!(
                parsed
                    .source
                    .losses
                    .iter()
                    .any(|loss| loss.kind == kind && loss.feature == feature),
                "missing {kind:?} {feature}: {:?}",
                parsed.source.losses
            );
        }
    }

    #[test]
    fn source_runs_record_hyperlink_membership() {
        let document = format!(
            r#"<w:document {W}><w:body><w:p>
                <w:r><w:t>before </w:t></w:r>
                <w:hyperlink w:anchor="section"><w:r><w:t>linked</w:t></w:r></w:hyperlink>
                <w:r><w:t> after</w:t></w:r>
            </w:p></w:body></w:document>"#
        );
        let parsed = parse_with_source(&docx_parts(&[("word/document.xml", &document)])).unwrap();
        let memberships: Vec<_> = parsed
            .source
            .nodes
            .iter()
            .filter_map(|node| match &node.metadata {
                Some(SourceMetadata::DocxRun { hyperlink, .. }) => {
                    Some((node.text.as_deref().unwrap_or(""), *hyperlink))
                }
                _ => None,
            })
            .collect();
        assert_eq!(memberships, [("before ", false), ("linked", true), (" after", false)]);
    }

    #[test]
    fn table_and_image_evidence_has_deterministic_native_locators() {
        let document = r#"<w:document
            xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
            xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
            xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
            <w:body>
                <w:p><w:r><w:drawing><a:blip r:embed="rId7"/></w:drawing></w:r></w:p>
                <w:tbl><w:tr><w:tc><w:p><w:r><w:t>a</w:t></w:r></w:p></w:tc>
                    <w:tc><w:p><w:r><w:t>b</w:t></w:r></w:p></w:tc></w:tr></w:tbl>
            </w:body></w:document>"#;
        let rels = r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
            <Relationship Id="rId7" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/pic.png"/>
        </Relationships>"#;
        let bytes = docx_parts(&[
            ("word/document.xml", document),
            ("word/_rels/document.xml.rels", rels),
            ("word/media/pic.png", "png"),
        ]);
        let first = parse_with_source(&bytes).unwrap();
        let second = parse_with_source(&bytes).unwrap();
        let selected = |parsed: &DocumentWithSource| {
            parsed
                .source
                .nodes
                .iter()
                .filter(|node| {
                    matches!(
                        node.locator.kind,
                        SourceNodeKind::Image
                            | SourceNodeKind::Table
                            | SourceNodeKind::Row
                            | SourceNodeKind::TableCell
                    )
                })
                .map(|node| node.locator.clone())
                .collect::<Vec<_>>()
        };
        assert_eq!(selected(&first), selected(&second));
        let image = first
            .source
            .nodes
            .iter()
            .find(|node| node.locator.kind == SourceNodeKind::Image)
            .unwrap();
        assert_eq!(image.locator.native_id.as_deref(), Some("rId7"));
        assert_eq!(image.locator.path, [0, 0]);
        let Some(crate::model::SourceMetadata::DocxImage { relationship_id, media_part }) =
            &image.metadata
        else {
            panic!("missing image metadata")
        };
        assert_eq!(relationship_id, "rId7");
        assert_eq!(media_part.as_deref(), Some("word/media/pic.png"));
        assert!(first.source.nodes.iter().any(|node| {
            node.locator.kind == SourceNodeKind::TableCell && node.locator.path == [0, 0, 1]
        }));
    }

    fn find_image(blocks: &[Block]) -> Option<&Inline> {
        blocks.iter().find_map(|b| match b {
            Block::Paragraph(inlines) => inlines.iter().find(|i| matches!(i, Inline::Image { .. })),
            _ => None,
        })
    }

    #[test]
    fn linked_image_relationship_becomes_an_external_source() {
        // M9: `r:link` with an external-mode relationship must carry the URL
        // instead of failing the internal-part loader.
        let document = r#"<w:document
            xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
            xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
            xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
            <w:body><w:p><w:r><w:drawing>
                <a:blip r:link="rId9"/>
            </w:drawing></w:r></w:p></w:body></w:document>"#;
        let rels = r#"<Relationships
            xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
            <Relationship Id="rId9"
                Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image"
                Target="https://e.com/pic.png" TargetMode="External"/>
            </Relationships>"#;
        let doc = parse(&docx(document, rels)).unwrap();
        let image = find_image(&doc.blocks).expect("image inline");
        let Inline::Image { source, .. } = image else { unreachable!() };
        assert_eq!(*source, ImageSource::External("https://e.com/pic.png".into()));
        assert!(doc.assets.is_empty(), "external images are not retained as assets");
    }

    fn numbering_with_start(start: &str) -> String {
        format!(
            r#"<w:numbering {W}>
            <w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0">
                <w:numFmt w:val="decimal"/><w:start w:val="{start}"/>
            </w:lvl></w:abstractNum>
            <w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>
            </w:numbering>"#
        )
    }

    fn numbered_paragraphs() -> String {
        let para = r#"<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr>
            <w:r><w:t>item</w:t></w:r></w:p>"#;
        format!(r#"<w:document {W}><w:body>{para}{para}</w:body></w:document>"#)
    }

    #[test]
    fn huge_numbering_start_values_cannot_overflow() {
        // H2: w:start is ST_DecimalNumber (xsd:int); out-of-range values are
        // clamped so document-order increments can never overflow.
        for start in ["18446744073709551615", "-5", "2147483647"] {
            let bytes = docx_parts(&[
                ("word/document.xml", &numbered_paragraphs()),
                ("word/numbering.xml", &numbering_with_start(start)),
            ]);
            let doc = parse(&bytes).expect(start);
            assert!(!doc.blocks.is_empty());
        }
    }

    #[test]
    fn partial_num_pr_inherits_property_by_property() {
        // M1: a direct numPr carrying only ilvl merges with the style's
        // numId instead of suppressing numbering.
        let document = format!(
            r#"<w:document {W}><w:body>
            <w:p><w:pPr><w:pStyle w:val="Listy"/>
                <w:numPr><w:ilvl w:val="1"/></w:numPr></w:pPr>
                <w:r><w:t>second level</w:t></w:r></w:p>
            </w:body></w:document>"#
        );
        let styles = format!(
            r#"<w:styles {W}>
            <w:style w:type="paragraph" w:styleId="Listy">
                <w:pPr><w:numPr><w:numId w:val="1"/></w:numPr></w:pPr>
            </w:style></w:styles>"#
        );
        let numbering = format!(
            r#"<w:numbering {W}>
            <w:abstractNum w:abstractNumId="0">
                <w:lvl w:ilvl="0"><w:numFmt w:val="decimal"/><w:start w:val="1"/></w:lvl>
                <w:lvl w:ilvl="1"><w:numFmt w:val="lowerLetter"/><w:start w:val="1"/></w:lvl>
            </w:abstractNum>
            <w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>
            </w:numbering>"#
        );
        let bytes = docx_parts(&[
            ("word/document.xml", &document),
            ("word/styles.xml", &styles),
            ("word/numbering.xml", &numbering),
        ]);
        let doc = parse(&bytes).unwrap();
        let Some(Block::List(list)) = doc.blocks.first() else {
            panic!("expected a list, got {:?}", doc.blocks.first());
        };
        assert_eq!(
            list.marker,
            crate::model::MarkerKind::LowerAlpha,
            "level 1 of the style's numbering"
        );
    }

    #[test]
    fn unmarked_run_edge_whitespace_is_kept() {
        // Converters that never write xml:space carry inter-word spacing on
        // run edges; dropping it glues the words together.
        let document = format!(
            r#"<w:document {W}><w:body><w:p>
            <w:r><w:t>This</w:t></w:r>
            <w:r><w:t> by-law</w:t></w:r>
            <w:r><w:t> grants</w:t></w:r>
            </w:p></w:body></w:document>"#
        );
        let doc = parse(&docx_parts(&[("word/document.xml", &document)])).unwrap();
        let Some(Block::Paragraph(inlines)) = doc.blocks.first() else { panic!() };
        assert_eq!(crate::model::inlines_to_plain_text(inlines), "This by-law grants");
    }

    #[test]
    fn page_break_between_runs_keeps_the_word_boundary() {
        // A w:br is unrepresentable in Markdown whatever its type, but the
        // runs it separates must not merge into a word the document never
        // had. A break ending a paragraph still leaves no stray marker.
        let cases = [
            (
                r#"<w:p><w:r><w:t>Alfa</w:t><w:br w:type="page"/><w:t>Beta</w:t></w:r></w:p>"#,
                "Alfa\\\nBeta\n",
            ),
            (
                r#"<w:p><w:r><w:t>Alfa</w:t><w:br w:type="page"/></w:r></w:p>
                <w:p><w:r><w:t>Beta</w:t></w:r></w:p>"#,
                "Alfa\n\nBeta\n",
            ),
        ];
        for (body, expected) in cases {
            let document = format!(r#"<w:document {W}><w:body>{body}</w:body></w:document>"#);
            let bytes = docx_parts(&[("word/document.xml", &document)]);
            let markdown = crate::to_markdown_bytes(&bytes, crate::Format::Docx).unwrap();
            assert_eq!(markdown, expected, "body: {body}");
        }
    }

    #[test]
    fn numbered_heading_keeps_its_number() {
        // H1: a heading style with numbering shows its label and advances
        // the sequence.
        let document = format!(
            r#"<w:document {W}><w:body>
            <w:p><w:pPr><w:pStyle w:val="H1"/></w:pPr><w:r><w:t>Intro</w:t></w:r></w:p>
            <w:p><w:pPr><w:pStyle w:val="H1"/></w:pPr><w:r><w:t>Details</w:t></w:r></w:p>
            </w:body></w:document>"#
        );
        let styles = format!(
            r#"<w:styles {W}>
            <w:style w:type="paragraph" w:styleId="H1"><w:name w:val="heading 1"/>
                <w:pPr><w:numPr><w:numId w:val="1"/></w:numPr></w:pPr>
            </w:style></w:styles>"#
        );
        let numbering = format!(
            r#"<w:numbering {W}>
            <w:abstractNum w:abstractNumId="0">
                <w:lvl w:ilvl="0"><w:numFmt w:val="decimal"/><w:start w:val="1"/>
                    <w:lvlText w:val="%1."/><w:pStyle w:val="H1"/></w:lvl>
            </w:abstractNum>
            <w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>
            </w:numbering>"#
        );
        let bytes = docx_parts(&[
            ("word/document.xml", &document),
            ("word/styles.xml", &styles),
            ("word/numbering.xml", &numbering),
        ]);
        let doc = parse(&bytes).unwrap();
        let headings: Vec<String> = doc
            .blocks
            .iter()
            .filter_map(|b| match b {
                Block::Heading { content, .. } => {
                    Some(crate::model::inlines_to_plain_text(content))
                }
                _ => None,
            })
            .collect();
        assert_eq!(headings, vec!["1. Intro", "2. Details"]);
    }
}
