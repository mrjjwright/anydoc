//! Block and inline walking for WordprocessingML parts.

use crate::error::ConvertError;
use crate::formats::docx::numbering::{Counters, Numbering};
use crate::formats::docx::styles::{Styles, on_off, rpr_delta};
use crate::model::{
    Block, Cell, GridBuilder, ImageSource, Inline, LinkTarget, NativeAttribute, NativeElement,
    NativeNode, NormalizedTextRange, NormalizedTextRole, ProjectionOrigin, SourceLocator,
    SourceLoss, SourceLossKind, SourceMap, SourceMetadata, SourceNode, SourceNodeKind, Style,
    SyntheticTextKind, TableKind, TextProjection, inlines_are_empty,
};
use crate::package::Package;
use crate::package::relationships::{RelTarget, Relationships, TargetMode, rel_target_bytes};
use crate::package::xml::{Element, ns};
use crate::shared::blockstyle::{BlockStyle, StyledRun};
use crate::shared::delta::rebase_emphasis;
use crate::shared::fields::{FieldFrame, field_result};
use crate::shared::header::resolve_header_rows;
use crate::shared::list::{ListEntry, ListKey, flush_list};
use crate::shared::math::{omath_para_to_tex, omath_to_tex};
use crate::shared::text::clean_text;
use std::cell::RefCell;
use std::collections::HashMap;

/// Namespaces whose markup this frontend understands; `mc:Choice` branches
/// requiring anything else fall back to `mc:Fallback`.
const SUPPORTED_NS: &[&str] = &[
    ns::W,
    ns::A,
    ns::PIC,
    ns::WP,
    ns::MC,
    ns::CHART,
    ns::DGM,
    ns::VML,
    ns::O_VML,
    ns::WPS,
    ns::WPG,
];

use crate::shared::assets::AssetSink;

pub(super) struct Ctx<'a, 'b> {
    pub pkg: &'b RefCell<Package<'a>>,
    pub rels: Relationships,
    pub base_part: String,
    pub styles: &'b Styles<'b>,
    pub numbering: &'b Numbering,
    pub counters: &'b RefCell<Counters>,
    pub assets: &'b RefCell<AssetSink>,
    pub source: &'b RefCell<DocxSource>,
}

impl<'a, 'b> Ctx<'a, 'b> {
    /// The same document-wide dependencies scoped to another package part
    /// (notes parts): only the relationships and base path change.
    pub fn for_part(&self, rels: Relationships, base_part: String) -> Ctx<'a, 'b> {
        Ctx {
            pkg: self.pkg,
            rels,
            base_part,
            styles: self.styles,
            numbering: self.numbering,
            counters: self.counters,
            assets: self.assets,
            source: self.source,
        }
    }

    /// Load an internal relationship target's bytes, resolved against this
    /// part. Failures degrade (log + `None`) per the unified policy;
    /// resource-limit errors always propagate.
    fn rel_part(&self, rel_id: &str) -> Result<Option<RelTarget>, ConvertError> {
        rel_target_bytes(self.pkg, &self.rels, &self.base_part, rel_id)
    }

    fn add_asset(
        &self,
        media_type: String,
        part: String,
        bytes: &[u8],
    ) -> Result<crate::model::AssetId, ConvertError> {
        self.assets.borrow_mut().add(media_type, part, bytes)
    }

    /// Pick the branch of an `mc:AlternateContent` to process.
    fn alternate_branch<'e>(&self, alt: &'e Element) -> Option<&'e Element> {
        crate::shared::mc::alternate_branch(alt, SUPPORTED_NS)
    }
}

/// The ordinal counter for `index` in a per-part counter vector.
fn slot(counters: &mut Vec<u32>, index: usize) -> &mut u32 {
    if counters.len() <= index {
        counters.resize(index + 1, 0);
    }
    &mut counters[index]
}

#[derive(Default)]
pub(super) struct DocxSource {
    pub map: SourceMap,
    /// Part path -> a small part index. A document touches a handful of
    /// parts, so every hot counter keys by that index and no per-paragraph,
    /// per-run or per-image `String` is allocated.
    part_index: HashMap<String, u32>,
    /// Each paragraph element's ordinal in its part, numbered once in document order the way
    /// the writer counts: every `p` element, self-closing or nested, read or not. A paragraph
    /// reached out of order, such as merged table-cell content, keeps its document ordinal.
    paragraph_order: HashMap<*const Element, u32>,
    next_table: Vec<u32>,
    next_unknown: Vec<u32>,
    next_run: HashMap<(u32, u32), u32>,
    next_image: HashMap<(u32, u32), u32>,
    content_offset: HashMap<(u32, u32), u32>,
}

impl DocxSource {
    /// The part's index, allocating its path only the first time it is seen.
    fn part_id(&mut self, part: &str) -> usize {
        if let Some(id) = self.part_index.get(part) {
            return *id as usize;
        }
        let id = self.part_index.len() as u32;
        self.part_index.insert(part.to_string(), id);
        id as usize
    }

    pub(super) fn native(
        &mut self,
        part: &str,
        kind: SourceNodeKind,
        native_id: Option<String>,
        path: Vec<u32>,
        element: NativeElement,
    ) {
        self.map.nodes.push(SourceNode {
            locator: SourceLocator {
                format: "docx".into(),
                part: part.into(),
                kind,
                native_id,
                native_name: None,
                path,
            },
            text: None,
            metadata: Some(SourceMetadata::DocxNative { element }),
        });
    }

    /// Record an unrecognised body-level element. Its ordinal comes from a
    /// per-part counter, never from rescanning the nodes already recorded.
    fn unknown(&mut self, part: &str, element: NativeElement) {
        let part_id = self.part_id(part);
        let ordinal = *slot(&mut self.next_unknown, part_id);
        self.next_unknown[part_id] = ordinal + 1;
        self.native(part, SourceNodeKind::Unknown, None, vec![ordinal], element);
    }

    pub(super) fn package_loss(&mut self, part: &str, kind: SourceLossKind, feature: &str) {
        self.map.losses.push(SourceLoss {
            owner: Some(SourceLocator {
                format: "docx".into(),
                part: part.into(),
                kind: SourceNodeKind::PackagePart,
                native_id: None,
                native_name: None,
                path: Vec::new(),
            }),
            kind,
            feature: feature.into(),
        });
    }
    /// Number every paragraph of one part before it is read. Parts are read one at a time,
    /// so the numbers of the part before are no longer needed.
    pub(super) fn number_paragraphs(&mut self, root: &Element) {
        self.paragraph_order.clear();
        let mut next = 0u32;
        let mut stack = vec![root];
        while let Some(element) = stack.pop() {
            if element.local == "p" {
                self.paragraph_order.insert(element as *const Element, next);
                next += 1;
            }
            // Children go on the stack in reverse, so they come off in document order.
            let at = stack.len();
            stack.extend(element.child_elems());
            stack[at..].reverse();
        }
    }

    fn paragraph(
        &mut self,
        element: &Element,
        part: &str,
        native_id: Option<String>,
        properties: Option<NativeElement>,
    ) -> SourceLocator {
        let ordinal = *self
            .paragraph_order
            .get(&(element as *const Element))
            .expect("a part's paragraphs are numbered before the part is read");
        let locator = SourceLocator {
            format: "docx".into(),
            part: part.to_string(),
            kind: SourceNodeKind::Paragraph,
            native_id,
            native_name: None,
            path: vec![ordinal],
        };
        self.map.nodes.push(SourceNode {
            locator: locator.clone(),
            text: None,
            metadata: Some(SourceMetadata::DocxParagraph { properties }),
        });
        locator
    }

    fn set_paragraph_text(&mut self, locator: &SourceLocator, text: String) {
        let paragraph = self
            .map
            .nodes
            .iter_mut()
            .find(|node| node.locator == *locator)
            .expect("a paragraph source node is recorded before its content is walked");
        paragraph.text = Some(text);
    }

    fn run(
        &mut self,
        paragraph: &SourceLocator,
        text: String,
        properties: Option<NativeElement>,
        hyperlink: bool,
    ) -> SourceLocator {
        let paragraph_ordinal = paragraph.path[0];
        let key = (self.part_id(&paragraph.part) as u32, paragraph_ordinal);
        let ordinal = self.next_run.entry(key).or_default();
        let locator = SourceLocator {
            format: "docx".into(),
            part: paragraph.part.clone(),
            kind: SourceNodeKind::Run,
            native_id: None,
            native_name: None,
            path: vec![paragraph_ordinal, *ordinal],
        };
        *ordinal += 1;
        self.map.nodes.push(SourceNode {
            locator: locator.clone(),
            text: Some(text),
            metadata: Some(SourceMetadata::DocxRun { properties, hyperlink }),
        });
        locator
    }

    fn loss(&mut self, owner: &SourceLocator, kind: SourceLossKind, feature: &str) {
        self.map.losses.push(SourceLoss {
            owner: Some(owner.clone()),
            kind,
            feature: feature.to_string(),
        });
    }

    fn table(&mut self, part: &str) -> SourceLocator {
        let part_id = self.part_id(part);
        let ordinal = *slot(&mut self.next_table, part_id);
        let locator = SourceLocator {
            format: "docx".into(),
            part: part.to_string(),
            kind: SourceNodeKind::Table,
            native_id: None,
            native_name: None,
            path: vec![ordinal],
        };
        self.next_table[part_id] = ordinal + 1;
        self.map.nodes.push(SourceNode { locator: locator.clone(), text: None, metadata: None });
        locator
    }

    fn table_child(&mut self, table: &SourceLocator, kind: SourceNodeKind, path: Vec<u32>) {
        self.map.nodes.push(SourceNode {
            locator: SourceLocator {
                format: "docx".into(),
                part: table.part.clone(),
                kind,
                native_id: None,
                native_name: None,
                path,
            },
            text: None,
            metadata: None,
        });
    }

    fn image(
        &mut self,
        paragraph: &SourceLocator,
        relationship_id: &str,
        media_part: Option<String>,
    ) {
        let key = (self.part_id(&paragraph.part) as u32, paragraph.path[0]);
        let ordinal = self.next_image.entry(key).or_default();
        self.map.nodes.push(SourceNode {
            locator: SourceLocator {
                format: "docx".into(),
                part: paragraph.part.clone(),
                kind: SourceNodeKind::Image,
                native_id: Some(relationship_id.to_string()),
                native_name: None,
                path: vec![paragraph.path[0], *ordinal],
            },
            text: None,
            metadata: Some(SourceMetadata::DocxImage {
                relationship_id: relationship_id.to_string(),
                media_part,
            }),
        });
        *ordinal += 1;
    }

    fn direct_text(&mut self, paragraph: &SourceLocator, source: SourceLocator, text: &str) {
        let key = (self.part_id(&paragraph.part) as u32, paragraph.path[0]);
        let start = self.content_offset.entry(key).or_default();
        let end = *start + text.len() as u32;
        self.map.projections.push(TextProjection {
            target: NormalizedTextRange {
                paragraph: paragraph.clone(),
                role: NormalizedTextRole::Content,
                start: *start,
                end,
            },
            origin: ProjectionOrigin::Direct { source },
        });
        *start = end;
    }

    fn advance_unmapped(&mut self, paragraph: &SourceLocator, bytes: u32) {
        let key = (self.part_id(&paragraph.part) as u32, paragraph.path[0]);
        *self.content_offset.entry(key).or_default() += bytes;
    }

    fn synthetic(
        &mut self,
        paragraph: &SourceLocator,
        role: NormalizedTextRole,
        text: &str,
        kind: SyntheticTextKind,
    ) {
        let key = (self.part_id(&paragraph.part) as u32, paragraph.path[0]);
        let start = match role {
            NormalizedTextRole::Content => *self.content_offset.entry(key).or_default(),
            NormalizedTextRole::ListLabel => 0,
        };
        let end = start + text.len() as u32;
        self.map.projections.push(TextProjection {
            target: NormalizedTextRange { paragraph: paragraph.clone(), role, start, end },
            origin: ProjectionOrigin::Synthetic { kind },
        });
        if role == NormalizedTextRole::Content {
            self.content_offset.insert(key, end);
        }
    }
}

pub(super) enum ParaKind {
    Heading {
        level: u8,
        /// The visible number of a numbered heading (with its trailing
        /// separator), prepended to the content: headings have no native
        /// numbering in the output.
        label: Option<String>,
        /// The heading style's own emphasis, subtracted from its runs.
        base: Style,
    },
    ListItem {
        ilvl: usize,
        key: ListKey,
        number: u64,
        label: Option<String>,
    },
    /// A paragraph whose style names a block container.
    Styled(BlockStyle),
    Plain,
}

/// Block runs a following paragraph may extend: a list being built, and a
/// styled container. Only one is ever open, so starting either closes the
/// other.
#[derive(Default)]
pub(super) struct Runs {
    list: Vec<ListEntry>,
    styled: StyledRun,
}

impl Runs {
    fn flush(&mut self, blocks: &mut Vec<Block>) {
        self.styled.flush(blocks);
        flush_list(blocks, &mut self.list);
    }
}

/// A paragraph's content in source order: inline runs interleaved with
/// block attachments (text boxes, charts) at their anchor positions.
pub(super) enum Piece {
    Inlines(Vec<Inline>),
    Blocks(Vec<Block>),
}

pub(super) fn parse_blocks(parent: &Element, ctx: &Ctx) -> Result<Vec<Block>, ConvertError> {
    let mut blocks: Vec<Block> = Vec::new();
    let mut runs = Runs::default();
    collect_blocks(parent, ctx, &mut blocks, &mut runs)?;
    runs.flush(&mut blocks);
    Ok(blocks)
}

fn collect_blocks(
    parent: &Element,
    ctx: &Ctx,
    blocks: &mut Vec<Block>,
    runs: &mut Runs,
) -> Result<(), ConvertError> {
    for child in parent.child_elems() {
        if child.is(ns::MC, "AlternateContent") {
            if let Some(branch) = ctx.alternate_branch(child) {
                collect_blocks(branch, ctx, blocks, runs)?;
            }
            continue;
        }
        if child.is(ns::M, "oMathPara") || child.is(ns::M, "oMath") {
            runs.flush(blocks);
            blocks.extend(omath_para_to_tex(child).into_iter().map(Block::Math));
            continue;
        }
        if child.ns.as_deref().is_none_or(|n| n != ns::W) {
            continue;
        }
        match child.local.as_str() {
            "p" => {
                let (kind, pieces) = parse_paragraph(child, ctx)?;
                emit_paragraph(kind, pieces, blocks, runs);
            }
            "tbl" => {
                runs.flush(blocks);
                blocks.extend(parse_table(child, ctx)?);
            }
            "sdt" => {
                if let Some(content) = child.find(ns::W, "sdtContent") {
                    collect_blocks(content, ctx, blocks, runs)?;
                }
            }
            "customXml" => collect_blocks(child, ctx, blocks, runs)?,
            "sectPr" => {}
            _ => {
                ctx.source.borrow_mut().unknown(&ctx.base_part, native_element(child));
                ctx.source.borrow_mut().package_loss(
                    &ctx.base_part,
                    SourceLossKind::Skipped,
                    &format!("w:{}", child.local),
                );
            }
        }
    }
    Ok(())
}

fn emit_paragraph(kind: ParaKind, pieces: Vec<Piece>, blocks: &mut Vec<Block>, runs: &mut Runs) {
    match kind {
        ParaKind::ListItem { ilvl, key, number, label } => {
            runs.styled.flush(blocks);
            let item = pieces_into_blocks(pieces);
            runs.list.push(ListEntry { level: ilvl, key, number, label, blocks: item });
        }
        ParaKind::Styled(style) => {
            flush_list(blocks, &mut runs.list);
            for piece in pieces {
                match piece {
                    Piece::Inlines(inlines) => runs.styled.push(style, inlines, blocks),
                    Piece::Blocks(attachments) => {
                        runs.styled.flush(blocks);
                        blocks.extend(attachments);
                    }
                }
            }
        }
        ParaKind::Heading { level, label, base } => {
            runs.flush(blocks);
            let mut label = label;
            let mut emitted_heading = false;
            for piece in pieces {
                match piece {
                    Piece::Inlines(mut content) if !inlines_are_empty(&content) => {
                        rebase_emphasis(&mut content, base);
                        if !emitted_heading {
                            if let Some(label) = label.take() {
                                content
                                    .insert(0, Inline::Text { text: label, style: Style::PLAIN });
                            }
                            blocks.push(Block::Heading { level, anchor: None, content });
                            emitted_heading = true;
                        } else {
                            // Attachments cannot be nested in a heading, so
                            // subsequent text becomes a paragraph.
                            blocks.push(Block::Paragraph(content));
                        }
                    }
                    Piece::Inlines(_) => {}
                    Piece::Blocks(attachments) => blocks.extend(attachments),
                }
            }
        }
        ParaKind::Plain => {
            runs.flush(blocks);
            blocks.extend(pieces_into_blocks(pieces));
        }
    }
}

fn parse_paragraph(p: &Element, ctx: &Ctx) -> Result<(ParaKind, Vec<Piece>), ConvertError> {
    let ppr = p.find(ns::W, "pPr");
    let paragraph_locator = ctx.source.borrow_mut().paragraph(
        p,
        &ctx.base_part,
        p.attr_qualified(ns::W14, "paraId").map(str::to_string),
        ppr.map(native_element),
    );
    let pstyle_id = ppr.and_then(|pr| pr.find(ns::W, "pStyle")).and_then(|e| e.attr(ns::W, "val"));

    // Direct paragraph properties overlay the style chain: an explicit
    // outlineLvl of 9 ("no outline level") turns a style heading off.
    let direct_outline: Option<Option<u8>> = ppr
        .and_then(|pr| pr.find(ns::W, "outlineLvl"))
        .and_then(|e| e.attr(ns::W, "val"))
        .and_then(|v| v.parse::<u8>().ok())
        .map(|l| if l < 9 { Some(l + 1) } else { None });
    let style_heading = match pstyle_id {
        Some(id) => ctx.styles.heading_level(id)?,
        None => None,
    };
    let heading = direct_outline.or(style_heading).flatten();
    let style_block = match pstyle_id {
        Some(id) => ctx.styles.block_style(id)?,
        None => None,
    };

    // Numbering resolves independently of heading semantics: a numbered
    // heading advances its sequence and keeps its number visible.
    let numbering = resolve_numbering(ppr, pstyle_id, ctx)?;

    // Toggle properties: the paragraph style chain's true-parity flips the
    // docDefaults base. Headings use the same resolution as body text.
    let parity = match pstyle_id {
        Some(id) => ctx.styles.run_toggles(id)?,
        None => Default::default(),
    };
    let paragraph_level = parity.apply_over(ctx.styles.doc_defaults);

    let kind = match heading {
        Some(level) => {
            let label = match &numbering {
                Some((_, key, number, label)) if key.marker.ordered() => {
                    Some(format!("{} ", label.clone().unwrap_or_else(|| key.marker.label(*number))))
                }
                _ => None,
            };
            ParaKind::Heading { level, label, base: paragraph_level }
        }
        None => match numbering {
            Some((ilvl, key, number, label)) => ParaKind::ListItem { ilvl, key, number, label },
            None => match style_block {
                Some(style) => ParaKind::Styled(style),
                None => ParaKind::Plain,
            },
        },
    };

    match &kind {
        ParaKind::Heading { label: Some(label), .. } => ctx.source.borrow_mut().synthetic(
            &paragraph_locator,
            NormalizedTextRole::Content,
            label,
            SyntheticTextKind::HeadingNumber,
        ),
        ParaKind::ListItem { key, number, label, .. } => {
            let resolved = label.clone().unwrap_or_else(|| key.marker.label(*number));
            ctx.source.borrow_mut().synthetic(
                &paragraph_locator,
                NormalizedTextRole::ListLabel,
                &resolved,
                SyntheticTextKind::ListLabel,
            )
        }
        _ => {}
    }

    let mut walker = InlineWalker::new(ctx, paragraph_level, paragraph_locator.clone());
    walker.walk(p)?;
    let pieces = walker.finish();
    let text = pieces
        .iter()
        .filter_map(|piece| match piece {
            Piece::Inlines(inlines) => Some(crate::model::inlines_to_plain_text(inlines)),
            Piece::Blocks(_) => None,
        })
        .collect::<String>();
    ctx.source.borrow_mut().set_paragraph_text(&paragraph_locator, text);
    Ok((kind, pieces))
}

/// Resolve a paragraph's effective numbering per ECMA-376: the direct
/// `numPr` children are tri-state and merge property-by-property with the
/// style-inherited `numPr` (a missing `numId`/`ilvl` inherits; an explicit
/// `numId` of 0 suppresses). Returns the level, list identity, effective
/// number, and composite label, advancing the instance counters.
#[expect(clippy::type_complexity)]
fn resolve_numbering(
    ppr: Option<&Element>,
    pstyle_id: Option<&str>,
    ctx: &Ctx,
) -> Result<Option<(usize, ListKey, u64, Option<String>)>, ConvertError> {
    let direct = ppr.and_then(|pr| pr.find(ns::W, "numPr"));
    let direct_num_id: Option<u64> = direct
        .and_then(|numpr| numpr.find(ns::W, "numId"))
        .and_then(|e| e.attr(ns::W, "val"))
        .and_then(|v| v.parse().ok());
    let direct_ilvl: Option<usize> = direct
        .and_then(|numpr| numpr.find(ns::W, "ilvl"))
        .and_then(|e| e.attr(ns::W, "val"))
        .and_then(|v| v.parse().ok());

    let num_id = match direct_num_id {
        Some(id) => Some(id),
        None => match pstyle_id {
            Some(id) => ctx.styles.style_num_pr(id)?,
            None => None,
        },
    };
    let Some(num_id) = num_id else {
        return Ok(None);
    };
    if num_id == 0 {
        // numId 0 is explicitly suppressed numbering.
        return Ok(None);
    }
    let Some(instance) = ctx.numbering.instance(num_id) else {
        log::debug!("paragraph references undefined numbering instance {num_id}");
        return Ok(None);
    };
    let ilvl = match (direct_ilvl, pstyle_id) {
        (Some(l), _) => l,
        // Style-referenced numbering carries no usable ilvl (§17.3.1.19);
        // the level comes from the abstract levels' pStyle bindings.
        (None, Some(id)) => ctx.styles.style_numbering_level(id, instance)?.unwrap_or(0),
        (None, None) => 0,
    };
    let def = &instance.levels[ilvl.min(crate::formats::docx::numbering::LEVELS - 1)];
    // A numFmt of "none" is explicitly suppressed numbering.
    let Some(marker) = def.marker else {
        return Ok(None);
    };
    let (number, label) = if marker.ordered() {
        ctx.counters.borrow_mut().next(num_id, ilvl, instance)
    } else {
        (0, None)
    };
    Ok(Some((ilvl, ListKey { instance: num_id, marker }, number, label)))
}

struct InlineWalker<'a, 'b, 'e> {
    ctx: &'e Ctx<'a, 'b>,
    base: Style,
    pieces: Vec<Piece>,
    current: Vec<Inline>,
    fields: Vec<FieldFrame>,
    paragraph: SourceLocator,
    mapping_enabled: bool,
    in_hyperlink: bool,
}

impl<'a, 'b, 'e> InlineWalker<'a, 'b, 'e> {
    fn new(ctx: &'e Ctx<'a, 'b>, base: Style, paragraph: SourceLocator) -> Self {
        InlineWalker {
            ctx,
            base,
            pieces: Vec::new(),
            current: Vec::new(),
            fields: Vec::new(),
            paragraph,
            mapping_enabled: true,
            in_hyperlink: false,
        }
    }

    fn push_unmapped(&mut self, inline: Inline) {
        match self.fields.last_mut() {
            Some(f) if f.in_result => f.inlines.push(inline),
            Some(_) => {}
            None => {
                let bytes = normalized_inline_bytes(&inline);
                self.ctx.source.borrow_mut().advance_unmapped(&self.paragraph, bytes);
                self.current.push(inline);
            }
        }
    }

    fn push_direct(&mut self, inline: Inline, source: &SourceLocator) {
        match self.fields.last_mut() {
            Some(f) if f.in_result => f.inlines.push(inline),
            Some(_) => {}
            None if self.mapping_enabled => {
                let text = normalized_inline_text(&inline);
                self.ctx.source.borrow_mut().direct_text(&self.paragraph, source.clone(), &text);
                self.current.push(inline);
            }
            None => self.current.push(inline),
        }
    }

    /// Content already accounted for by a nested walker, such as hyperlink
    /// children. Wrapping it must not advance the paragraph stream twice.
    fn push_projected(&mut self, inline: Inline) {
        match self.fields.last_mut() {
            Some(f) if f.in_result => f.inlines.push(inline),
            Some(_) => {}
            None => self.current.push(inline),
        }
    }

    /// Attach block content at the current position in run order.
    fn push_blocks(&mut self, blocks: Vec<Block>) {
        if blocks.is_empty() {
            return;
        }
        if !self.current.is_empty() {
            self.pieces.push(Piece::Inlines(std::mem::take(&mut self.current)));
        }
        self.pieces.push(Piece::Blocks(blocks));
    }

    fn walk(&mut self, elem: &Element) -> Result<(), ConvertError> {
        for child in elem.child_elems() {
            if child.is(ns::MC, "AlternateContent") {
                if let Some(branch) = self.ctx.alternate_branch(child) {
                    self.walk(branch)?;
                }
                continue;
            }
            if child.is(ns::M, "oMathPara") {
                // A math paragraph is displayed on its own line.
                self.push_blocks(omath_para_to_tex(child).into_iter().map(Block::Math).collect());
                continue;
            }
            if child.is(ns::M, "oMath") {
                let tex = omath_to_tex(child);
                if !tex.is_empty() {
                    self.push_unmapped(Inline::Math(tex));
                }
                continue;
            }
            if child.ns.as_deref().is_none_or(|n| n != ns::W) {
                continue;
            }
            match child.local.as_str() {
                "pPr" => {}
                "r" => self.walk_run(child)?,
                "hyperlink" => {
                    let target = self.hyperlink_link_target(child);
                    let mut inner = InlineWalker::new(self.ctx, self.base, self.paragraph.clone());
                    inner.mapping_enabled = self.mapping_enabled && self.fields.is_empty();
                    inner.in_hyperlink = true;
                    inner.walk(child)?;
                    let (content, attachments) = split_pieces(inner.finish());
                    if let Some(target) = target {
                        // An empty label still keeps a resolved target: the
                        // renderer shows the URL as the link text.
                        self.push_projected(Inline::Link { content, target });
                    } else {
                        for inline in content {
                            self.push_projected(inline);
                        }
                    }
                    self.push_blocks(attachments);
                }
                "fldSimple" => {
                    self.ctx.source.borrow_mut().loss(
                        &self.paragraph,
                        SourceLossKind::Flattened,
                        "w:fldSimple",
                    );
                    let instr = child.attr(ns::W, "instr").unwrap_or("").to_string();
                    let mut inner = InlineWalker::new(self.ctx, self.base, self.paragraph.clone());
                    inner.mapping_enabled = false;
                    inner.walk(child)?;
                    let (content, attachments) = split_pieces(inner.finish());
                    self.push_field_result(&instr, content);
                    self.push_blocks(attachments);
                }
                "bookmarkStart" => {
                    if let Some(name) = child.attr(ns::W, "name")
                        && name != "_GoBack"
                    {
                        self.push_unmapped(Inline::Anchor(name.to_string()));
                    }
                }
                "sdt" => {
                    self.ctx.source.borrow_mut().loss(
                        &self.paragraph,
                        SourceLossKind::Flattened,
                        "w:sdt",
                    );
                    if let Some(checked) = docx_checkbox_state(child) {
                        // A checkbox SDT's content is Word's display glyph for
                        // the same state. Emit the semantic control once rather
                        // than treating that glyph as ordinary text.
                        self.push_unmapped(Inline::Checkbox(checked));
                    } else if let Some(content) = child.find(ns::W, "sdtContent") {
                        self.walk(content)?;
                    }
                }
                // `moveTo` is moved-in text — part of the final document;
                // `customXml` wraps ordinary run content.
                "smartTag" | "bdo" | "dir" | "customXml" => self.walk(child)?,
                "ins" | "moveTo" => {
                    self.ctx.source.borrow_mut().loss(
                        &self.paragraph,
                        SourceLossKind::Flattened,
                        &format!("w:{}", child.local),
                    );
                    self.walk(child)?;
                }
                "del" | "moveFrom" => self.ctx.source.borrow_mut().loss(
                    &self.paragraph,
                    SourceLossKind::Skipped,
                    &format!("w:{}", child.local),
                ),
                "commentRangeStart" | "commentRangeEnd" | "commentReference" => {
                    self.ctx.source.borrow_mut().loss(
                        &self.paragraph,
                        SourceLossKind::Skipped,
                        &format!("w:{}", child.local),
                    );
                }
                _ => self.ctx.source.borrow_mut().loss(
                    &self.paragraph,
                    SourceLossKind::Skipped,
                    &format!("w:{}", child.local),
                ),
            }
        }
        Ok(())
    }

    fn hyperlink_link_target(&self, link: &Element) -> Option<LinkTarget> {
        if let Some(id) = link.attr_qualified(ns::R, "id")
            && let Some(rel) = self.ctx.rels.get(id)
        {
            return Some(crate::shared::fields::classify_rel_target(
                rel.mode == TargetMode::External,
                &rel.target,
            ));
        }
        link.attr(ns::W, "anchor").map(|a| LinkTarget::Anchor(a.to_string()))
    }

    fn walk_run(&mut self, run: &Element) -> Result<(), ConvertError> {
        let source = self.ctx.source.borrow_mut().run(
            &self.paragraph,
            native_run_text(run),
            run.find(ns::W, "rPr").map(native_element),
            self.in_hyperlink,
        );
        let style = match run.find(ns::W, "rPr") {
            Some(rpr) => {
                // Character-style chain: another toggle layer over the
                // paragraph-level value. Direct formatting is absolute.
                let char_parity = match rpr.find(ns::W, "rStyle").and_then(|e| e.attr(ns::W, "val"))
                {
                    Some(id) => self.ctx.styles.run_toggles(id)?,
                    None => Default::default(),
                };
                let with_char = char_parity.apply_over(self.base);
                rpr_delta(rpr).apply(with_char)
            }
            None => self.base,
        };
        self.walk_run_content(run, style, &source)
    }

    fn walk_run_content(
        &mut self,
        run: &Element,
        style: Style,
        source: &SourceLocator,
    ) -> Result<(), ConvertError> {
        for child in run.child_elems() {
            if child.is(ns::MC, "AlternateContent") {
                if let Some(branch) = self.ctx.alternate_branch(child) {
                    self.walk_run_content(branch, style, source)?;
                }
                continue;
            }
            let in_w = child.ns.as_deref().is_some_and(|n| n == ns::W);
            if !in_w {
                continue;
            }
            match child.local.as_str() {
                "t" => {
                    // Run edges carry the spacing between words in documents
                    // that never mark xml:space, and XML leaves unmarked
                    // whitespace to the application, so it is kept.
                    let text = clean_text(child.text().as_ref());
                    if !text.is_empty() {
                        self.push_direct(Inline::Text { text, style }, source);
                    }
                }
                "tab" | "ptab" => {
                    self.push_direct(Inline::Text { text: " ".into(), style: Style::PLAIN }, source)
                }
                // Markdown has no pages or columns, but every w:br still
                // separates the runs around it: dropping a page break
                // outright would join the words on either side. One left at
                // the end of a paragraph is trimmed when the block renders.
                "br" => self.push_direct(Inline::LineBreak, source),
                "cr" => self.push_direct(Inline::LineBreak, source),
                "footnoteReference" => {
                    if let Some(id) = child.attr(ns::W, "id") {
                        self.push_unmapped(Inline::NoteRef(format!("fn{id}")));
                    }
                }
                "endnoteReference" => {
                    if let Some(id) = child.attr(ns::W, "id") {
                        self.push_unmapped(Inline::NoteRef(format!("en{id}")));
                    }
                }
                "drawing" | "pict" | "object" => self.walk_drawing(child)?,
                "fldChar" => match child.attr(ns::W, "fldCharType") {
                    Some("begin") => self.fields.push(FieldFrame::default()),
                    Some("separate") => {
                        if let Some(f) = self.fields.last_mut() {
                            f.in_result = true;
                        }
                    }
                    Some("end") => {
                        if let Some(FieldFrame { instr, inlines, .. }) = self.fields.pop() {
                            self.push_field_result(&instr, inlines);
                        }
                    }
                    _ => {}
                },
                "instrText" => {
                    if let Some(f) = self.fields.last_mut() {
                        f.instr.push_str(&child.text());
                    }
                }
                _ => {}
            }
        }
        Ok(())
    }

    /// Drawings, VML picts, and embedded objects: text boxes become block
    /// attachments at this position; images/charts/diagrams/objects resolve
    /// through relationships.
    fn walk_drawing(&mut self, elem: &Element) -> Result<(), ConvertError> {
        // Text boxes first: their content is the drawing's content.
        let mut boxes = Vec::new();
        collect_text_boxes(elem, &mut boxes);
        if !boxes.is_empty() {
            let mut blocks = Vec::new();
            for tb in boxes {
                blocks.extend(parse_blocks(tb, self.ctx)?);
            }
            self.push_blocks(blocks);
            return Ok(());
        }

        let descr = elem
            .first_descendant(ns::WP, "docPr")
            .and_then(|d| d.attr(ns::WP, "descr"))
            .map(clean_text)
            .unwrap_or_default();

        // Charts and SmartArt render their textual content.
        if let Some(chart_ref) = elem.first_descendant(ns::CHART, "chart")
            && let Some(rel_id) = chart_ref.attr_qualified(ns::R, "id")
        {
            self.push_blocks(self.chart_blocks(rel_id)?);
            return Ok(());
        }
        if let Some(rel_ids) = elem.first_descendant(ns::DGM, "relIds")
            && let Some(rel_id) = rel_ids.attr_qualified(ns::R, "dm")
        {
            self.push_blocks(self.diagram_blocks(rel_id)?);
            return Ok(());
        }

        // Embedded OLE objects come before images: standard Word OLE markup
        // carries a VML preview image next to the o:OLEObject, and the
        // object's identity and payload must win over its preview.
        if let Some(ole) = elem.first_descendant(ns::O_VML, "OLEObject") {
            let prog_id = ole.attr(ns::O_VML, "ProgID").unwrap_or("object").to_string();
            let alt = if descr.trim().is_empty() {
                format!("Embedded object: {prog_id}")
            } else {
                descr.clone()
            };
            let source = match ole.attr_qualified(ns::R, "id") {
                Some(rel_id) => match self.ctx.rel_part(rel_id)? {
                    Some((part, bytes)) => Some(ImageSource::Asset(self.ctx.add_asset(
                        "application/vnd.ms-ole-object".into(),
                        part,
                        &bytes,
                    )?)),
                    None => None,
                },
                None => None,
            };
            self.push_unmapped(Inline::Image {
                alt,
                source: source.unwrap_or(ImageSource::Unavailable),
            });
            return Ok(());
        }

        // Bitmap images: DrawingML blip or VML imagedata.
        let image_rel = elem
            .first_descendant(ns::A, "blip")
            .and_then(|b| {
                b.attr_qualified(ns::R, "embed").or_else(|| b.attr_qualified(ns::R, "link"))
            })
            .or_else(|| {
                elem.first_descendant(ns::VML, "imagedata")
                    .and_then(|i| i.attr_qualified(ns::R, "id"))
            });
        if let Some(rel_id) = image_rel {
            let media_part = self.ctx.rels.get(rel_id).and_then(|rel| {
                (rel.mode == TargetMode::Internal)
                    .then(|| crate::package::path::resolve(&self.ctx.base_part, &rel.target).ok())
                    .flatten()
                    .map(|target| target.path)
            });
            self.ctx.source.borrow_mut().image(&self.paragraph, rel_id, media_part);
            // External-mode targets (`r:link`) become external image
            // sources; embedded targets are retained as assets.
            let source = crate::shared::assets::rel_image_source(
                self.ctx.pkg,
                &self.ctx.rels,
                &self.ctx.base_part,
                self.ctx.assets,
                rel_id,
            )?;
            match source {
                Some(source) => self.push_unmapped(Inline::Image { alt: descr, source }),
                None => {
                    if !descr.trim().is_empty() {
                        self.push_unmapped(Inline::Image {
                            alt: descr,
                            source: ImageSource::Unavailable,
                        });
                    }
                }
            }
            return Ok(());
        }

        if !descr.trim().is_empty() {
            self.push_unmapped(Inline::Image { alt: descr, source: ImageSource::Unavailable });
        }
        Ok(())
    }

    /// Textual extraction of a chart part via `shared::drawingml`.
    fn chart_blocks(&self, rel_id: &str) -> Result<Vec<Block>, ConvertError> {
        let Some((part, bytes)) = self.ctx.rel_part(rel_id)? else {
            return Ok(Vec::new());
        };
        match crate::package::xml::parse_xml(&bytes) {
            Ok(root) => Ok(crate::shared::drawingml::chart_blocks(&root)),
            Err(e) if e.is_fatal() => Err(e),
            Err(e) => {
                log::warn!("skipping corrupt chart part {part}: {e}");
                Ok(Vec::new())
            }
        }
    }

    /// Textual extraction of a SmartArt data part via `shared::drawingml`.
    fn diagram_blocks(&self, rel_id: &str) -> Result<Vec<Block>, ConvertError> {
        let Some((part, bytes)) = self.ctx.rel_part(rel_id)? else {
            return Ok(Vec::new());
        };
        match crate::package::xml::parse_xml(&bytes) {
            Ok(root) => Ok(crate::shared::drawingml::diagram_blocks(&root)),
            Err(e) if e.is_fatal() => Err(e),
            Err(e) => {
                log::warn!("skipping corrupt diagram part {part}: {e}");
                Ok(Vec::new())
            }
        }
    }

    fn push_field_result(&mut self, instr: &str, content: Vec<Inline>) {
        for inline in field_result(instr, content) {
            self.push_unmapped(inline);
        }
    }

    fn finish(mut self) -> Vec<Piece> {
        while let Some(frame) = self.fields.pop() {
            for inline in frame.inlines {
                self.push_unmapped(inline);
            }
        }
        if !self.current.is_empty() {
            self.pieces.push(Piece::Inlines(self.current));
        }
        self.pieces
    }
}

fn docx_checkbox_state(sdt: &Element) -> Option<bool> {
    let properties = sdt.find(ns::W, "sdtPr")?;
    let checkbox = properties.find(ns::W14, "checkbox")?;
    let value = checkbox.find(ns::W14, "checked")?.attr(ns::W14, "val")?;
    Some(matches!(value, "1" | "true" | "on"))
}

fn normalized_inline_bytes(inline: &Inline) -> u32 {
    match inline {
        Inline::Text { text, .. } => text.len() as u32,
        Inline::Link { content, .. } => content.iter().map(normalized_inline_bytes).sum(),
        Inline::Image { alt, .. } => alt.len() as u32,
        Inline::LineBreak => 1,
        Inline::Math(tex) => tex.len() as u32,
        Inline::Checkbox(_) => 3,
        Inline::Anchor(_) | Inline::NoteRef(_) => 0,
    }
}

pub(super) fn native_element(element: &Element) -> NativeElement {
    NativeElement {
        namespace: element.ns.as_deref().map(str::to_string),
        name: element.local.clone(),
        attributes: element
            .attrs
            .iter()
            .map(|attribute| NativeAttribute {
                namespace: attribute.ns.as_deref().map(str::to_string),
                name: attribute.local.clone(),
                value: attribute.value.clone(),
            })
            .collect(),
        children: element
            .children
            .iter()
            .map(|child| match child {
                crate::package::xml::Node::Elem(element) => {
                    NativeNode::Element(native_element(element))
                }
                crate::package::xml::Node::Text(text) => NativeNode::Text(text.clone()),
            })
            .collect(),
    }
}

fn normalized_inline_text(inline: &Inline) -> String {
    match inline {
        Inline::Text { text, .. } => text.clone(),
        Inline::LineBreak => "\n".into(),
        _ => unreachable!("only direct text and breaks receive direct projections"),
    }
}

fn native_run_text(run: &Element) -> String {
    let mut text = String::new();
    for child in run.child_elems() {
        if child.is(ns::W, "t") || child.is(ns::W, "instrText") {
            text.push_str(&child.text());
        } else if child.is(ns::W, "tab") || child.is(ns::W, "ptab") {
            text.push('\t');
        } else if child.is(ns::W, "br") || child.is(ns::W, "cr") {
            text.push('\n');
        }
    }
    text
}

fn split_pieces(pieces: Vec<Piece>) -> (Vec<Inline>, Vec<Block>) {
    let mut inlines = Vec::new();
    let mut blocks = Vec::new();
    for piece in pieces {
        match piece {
            Piece::Inlines(mut i) => inlines.append(&mut i),
            Piece::Blocks(b) => blocks.extend(b),
        }
    }
    (inlines, blocks)
}

fn pieces_into_blocks(pieces: Vec<Piece>) -> Vec<Block> {
    let mut blocks = Vec::new();
    for piece in pieces {
        match piece {
            // Visually empty inlines still become a paragraph: a
            // bookmark-only one carries the anchor link resolution binds to.
            Piece::Inlines(inlines) => blocks.push(Block::Paragraph(inlines)),
            Piece::Blocks(attachments) => blocks.extend(attachments),
        }
    }
    blocks
}

/// Find text-box content (`w:txbxContent`) in a drawing or VML pict, skipping
/// `mc:Fallback` so AlternateContent shapes aren't collected twice.
fn collect_text_boxes<'e>(elem: &'e Element, out: &mut Vec<&'e Element>) {
    for child in elem.child_elems() {
        if child.is(ns::MC, "Fallback") {
            continue;
        }
        if child.is(ns::W, "txbxContent") {
            out.push(child);
        } else {
            collect_text_boxes(child, out);
        }
    }
}

// ---------------------------------------------------------------------------
// Tables

struct TcInfo<'e> {
    elem: Option<&'e Element>,
    /// Legacy `hMerge` continuation cells folded into this origin.
    merged: Vec<&'e Element>,
    col_span: usize,
    row_span: usize,
    /// vMerge continuation: this position belongs to the origin above.
    covered: bool,
}

impl TcInfo<'_> {
    /// Empty single-column filler for `gridBefore`/`gridAfter` positions.
    fn filler() -> Self {
        TcInfo { elem: None, merged: Vec::new(), col_span: 1, row_span: 1, covered: false }
    }
}

/// A `w:trPr` grid filler count (`gridBefore`/`gridAfter`).
fn grid_filler(trpr: Option<&Element>, name: &str) -> usize {
    trpr.and_then(|p| p.find(ns::W, name))
        .and_then(|e| e.attr(ns::W, "val"))
        .and_then(|v| v.parse().ok())
        .unwrap_or(0)
        .min(1000)
}

pub(super) fn parse_table(tbl: &Element, ctx: &Ctx) -> Result<Vec<Block>, ConvertError> {
    let table_locator = ctx.source.borrow_mut().table(&ctx.base_part);
    for (row_index, row) in tbl.find_all(ns::W, "tr").enumerate() {
        ctx.source.borrow_mut().table_child(
            &table_locator,
            SourceNodeKind::Row,
            vec![table_locator.path[0], row_index as u32],
        );
        for (cell_index, _) in row.find_all(ns::W, "tc").enumerate() {
            ctx.source.borrow_mut().table_child(
                &table_locator,
                SourceNodeKind::TableCell,
                vec![table_locator.path[0], row_index as u32, cell_index as u32],
            );
        }
    }
    // Collect the raw cell matrix first so vertical merges can be resolved
    // into row spans before the grid is built. gridBefore/gridAfter filler
    // materializes as empty cells so every cell keeps its grid column.
    let mut matrix: Vec<Vec<TcInfo>> = Vec::new();
    for tr in tbl.find_all(ns::W, "tr") {
        let trpr = tr.find(ns::W, "trPr");
        let mut row = Vec::new();
        row.extend((0..grid_filler(trpr, "gridBefore")).map(|_| TcInfo::filler()));
        collect_row_cells(tr, &mut row);
        row.extend((0..grid_filler(trpr, "gridAfter")).map(|_| TcInfo::filler()));
        matrix.push(row);
    }
    // Active vertical-merge chains by grid column.
    let mut active: HashMap<usize, (usize, usize)> = HashMap::new();
    let rows_len = matrix.len();
    for r in 0..rows_len {
        let mut col = 0usize;
        let mut next_active: Vec<(usize, (usize, usize))> = Vec::new();
        for i in 0..matrix[r].len() {
            let (covered, span) = (matrix[r][i].covered, matrix[r][i].col_span);
            if covered {
                if let Some(&(orow, oidx)) = active.get(&col) {
                    matrix[orow][oidx].row_span += 1;
                    for c in col..col + span {
                        next_active.push((c, (orow, oidx)));
                    }
                } else {
                    matrix[r][i].covered = false; // stray continuation
                }
            } else {
                for c in col..col + span {
                    next_active.push((c, (r, i)));
                }
            }
            col += span;
        }
        active = next_active.into_iter().collect();
    }

    // tblHeader is ST_OnOff: an explicit false value is not a header row.
    let header_rows = tbl
        .find_all(ns::W, "tr")
        .take_while(|tr| tr.find(ns::W, "trPr").and_then(|p| on_off(p, "tblHeader")) == Some(true))
        .count();

    let mut builder = GridBuilder::new();
    for row in &matrix {
        builder.next_row();
        for tc in row {
            if tc.covered {
                for _ in 0..tc.col_span {
                    builder.covered();
                }
            } else {
                let mut blocks = match tc.elem {
                    Some(elem) => parse_blocks(elem, ctx)?,
                    None => Vec::new(),
                };
                for merged in &tc.merged {
                    blocks.extend(parse_blocks(merged, ctx)?);
                }
                builder.place(Cell::spanning(blocks, tc.col_span as u32, tc.row_span as u32))?;
            }
        }
    }
    let mut table = builder.finish(TableKind::Data);
    if table.grid.is_empty() {
        return Ok(Vec::new());
    }
    table.header_rows = resolve_header_rows(&table, header_rows);
    Ok(vec![Block::Table(table)])
}

fn collect_row_cells<'e>(parent: &'e Element, cells: &mut Vec<TcInfo<'e>>) {
    for child in parent.child_elems() {
        if child.ns.as_deref().is_none_or(|n| n != ns::W) {
            continue;
        }
        match child.local.as_str() {
            "tc" => {
                let tcpr = child.find(ns::W, "tcPr");
                let covered = tcpr
                    .and_then(|p| p.find(ns::W, "vMerge"))
                    .is_some_and(|v| !matches!(v.attr(ns::W, "val"), Some("restart")));
                let col_span: usize = tcpr
                    .and_then(|p| p.find(ns::W, "gridSpan"))
                    .and_then(|e| e.attr(ns::W, "val"))
                    .and_then(|v| v.parse().ok())
                    .unwrap_or(1)
                    .clamp(1, 1000);
                // Legacy hMerge: a non-restart hMerge cell folds into the
                // preceding origin, widening its span.
                let hmerge_cont = tcpr
                    .and_then(|p| p.find(ns::W, "hMerge"))
                    .is_some_and(|h| !matches!(h.attr(ns::W, "val"), Some("restart")));
                if hmerge_cont
                    && let Some(prev) = cells.last_mut()
                    && !prev.covered
                {
                    prev.col_span += col_span;
                    prev.merged.push(child);
                    continue;
                }
                cells.push(TcInfo {
                    elem: Some(child),
                    merged: Vec::new(),
                    col_span,
                    row_span: 1,
                    covered,
                });
            }
            "sdt" => {
                if let Some(content) = child.find(ns::W, "sdtContent") {
                    collect_row_cells(content, cells);
                }
            }
            "customXml" => collect_row_cells(child, cells),
            _ => {}
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::model::MarkerKind;

    fn text(value: &str) -> Piece {
        Piece::Inlines(vec![Inline::plain(value)])
    }

    fn assert_text(block: &Block, expected: &str) {
        let Block::Paragraph(inlines) = block else { panic!("expected paragraph: {block:?}") };
        assert_eq!(crate::model::inlines_to_plain_text(inlines), expected);
    }

    #[test]
    fn heading_attachments_keep_source_order() {
        let mut blocks = Vec::new();
        emit_paragraph(
            ParaKind::Heading { level: 2, label: None, base: Style::PLAIN },
            vec![text("before"), Piece::Blocks(vec![Block::Rule]), text("after")],
            &mut blocks,
            &mut Runs::default(),
        );
        let [Block::Heading { content, .. }, Block::Rule, after] = &blocks[..] else {
            panic!("unexpected blocks: {blocks:?}")
        };
        assert_eq!(crate::model::inlines_to_plain_text(content), "before");
        assert_text(after, "after");
    }

    #[test]
    fn list_attachments_keep_source_order_inside_the_item() {
        let mut blocks = Vec::new();
        let mut runs = Runs::default();
        emit_paragraph(
            ParaKind::ListItem {
                ilvl: 0,
                key: ListKey { instance: 1, marker: MarkerKind::Bullet },
                number: 0,
                label: None,
            },
            vec![text("before"), Piece::Blocks(vec![Block::Rule]), text("after")],
            &mut blocks,
            &mut runs,
        );
        runs.flush(&mut blocks);
        let [Block::List(list)] = &blocks[..] else { panic!("unexpected blocks: {blocks:?}") };
        let [before, Block::Rule, after] = &list.items[0].blocks[..] else {
            panic!("unexpected item: {:?}", list.items[0].blocks)
        };
        assert_text(before, "before");
        assert_text(after, "after");
    }

    #[test]
    fn a_bookmark_only_paragraph_keeps_its_anchor() {
        // `inlines_are_empty` is true of a lone anchor, but dropping the
        // paragraph would strip the target a link resolves against.
        let mut blocks = Vec::new();
        emit_paragraph(
            ParaKind::Plain,
            vec![Piece::Inlines(vec![Inline::Anchor("mark".into())])],
            &mut blocks,
            &mut Runs::default(),
        );
        let [Block::Paragraph(inlines)] = &blocks[..] else { panic!("{blocks:?}") };
        assert!(matches!(inlines[..], [Inline::Anchor(_)]), "{inlines:?}");
    }

    #[test]
    fn an_empty_list_item_carries_no_blocks() {
        let mut blocks = Vec::new();
        let mut runs = Runs::default();
        emit_paragraph(
            ParaKind::ListItem {
                ilvl: 0,
                key: ListKey { instance: 1, marker: MarkerKind::Bullet },
                number: 0,
                label: None,
            },
            Vec::new(),
            &mut blocks,
            &mut runs,
        );
        runs.flush(&mut blocks);
        let [Block::List(list)] = &blocks[..] else { panic!("{blocks:?}") };
        assert!(list.items[0].blocks.is_empty(), "{:?}", list.items[0].blocks);
    }

    #[test]
    fn attachments_split_styled_runs_in_place() {
        let mut blocks = Vec::new();
        let mut runs = Runs::default();
        emit_paragraph(
            ParaKind::Styled(BlockStyle::Code),
            vec![text("before"), Piece::Blocks(vec![Block::Rule]), text("after")],
            &mut blocks,
            &mut runs,
        );
        runs.flush(&mut blocks);
        let [
            Block::CodeBlock { text: before, .. },
            Block::Rule,
            Block::CodeBlock { text: after, .. },
        ] = &blocks[..]
        else {
            panic!("unexpected blocks: {blocks:?}")
        };
        assert_eq!(before, "before");
        assert_eq!(after, "after");
    }
}
