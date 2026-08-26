//! OOXML PresentationML (.pptx / .pptm / .ppsx): slides in `sldIdLst` order,
//! with the full text cascade - slide -> layout -> master placeholder /
//! `txStyles` -> presentation defaults. Speaker notes are included (fixed
//! policy), rendered as a quote after each slide's content.

mod cascade;

use crate::error::ConvertError;
use crate::model::{
    Block, Cell, Document, DocumentWithSource, GridBuilder, ImageSource, Inline, LinkTarget,
    NativeAttribute, NativeElement, NativeNode, NormalizedTextRange, NormalizedTextRole,
    PptxShapeSource, PptxTransform, ProjectionOrigin, SourceLocator, SourceLoss, SourceLossKind,
    SourceMap, SourceMetadata, SourceNode, SourceNodeKind, Style, TableKind, TextProjection,
    inlines_are_empty,
};
use crate::package::relationships::{
    RelTarget, Relationships, TargetMode, read_rels, rel_target_bytes, rel_type, rels_part_for,
};
use crate::package::xml::{Element, ns, parse_xml};
use crate::package::{Package, archive::probe_ole, path};
use crate::shared::assets::AssetSink;
use crate::shared::delta::rebase_emphasis;
use crate::shared::fields::classify_rel_target;
use crate::shared::header::resolve_header_rows;
use crate::shared::list::{ListEntry, ListKey, MarkerKind, flush_list};
use crate::shared::math::{math_lines, omath_para_to_tex};
use crate::shared::text::clean_text;
use cascade::{Bullet, LevelStyle, Placeholder, TextProps, TitleClass};
use std::cell::{Cell as StdCell, RefCell};
use std::collections::HashMap;

const LAYOUT_REL: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout";
const MASTER_REL: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster";
const NOTES_REL: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesSlide";
const SLIDE_REL: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide";

/// Namespaces whose markup this frontend understands; `mc:Choice` branches
/// requiring anything else fall back to `mc:Fallback`.
const SUPPORTED_NS: &[&str] = &[ns::P, ns::A, ns::R, ns::MC, ns::A14];

struct LayoutInfo {
    placeholders: Vec<Placeholder>,
    master_path: Option<String>,
}

struct MasterInfo {
    title: LevelStyle,
    body: LevelStyle,
    other: LevelStyle,
    placeholders: Vec<Placeholder>,
}

pub fn parse(bytes: &[u8]) -> Result<Document, ConvertError> {
    Ok(parse_with_source(bytes)?.document)
}

#[derive(Default)]
struct PptxSource {
    map: SourceMap,
}

impl PptxSource {
    fn push(
        &mut self,
        part: &str,
        kind: SourceNodeKind,
        native_id: Option<String>,
        native_name: Option<String>,
        path: Vec<u32>,
        text: Option<String>,
    ) -> SourceLocator {
        let locator = SourceLocator {
            format: "pptx".into(),
            part: part.into(),
            kind,
            native_id,
            native_name,
            path,
        };
        self.map.nodes.push(SourceNode { locator: locator.clone(), text, metadata: None });
        locator
    }

    fn loss(&mut self, owner: &SourceLocator, kind: SourceLossKind, feature: &str) {
        self.map.losses.push(SourceLoss {
            owner: Some(owner.clone()),
            kind,
            feature: feature.into(),
        });
    }
}

/// Parse PPTX content while retaining slide, shape, text-body, paragraph and run provenance.
pub fn parse_with_source(bytes: &[u8]) -> Result<DocumentWithSource, ConvertError> {
    let pkg = match Package::open(bytes) {
        Ok(p) => p,
        Err(e) => return Err(probe_ole(bytes).unwrap_or(e)),
    };
    let pkg = RefCell::new(pkg);

    // OPC part discovery: the presentation part comes from the package-level
    // officeDocument relationship, with the conventional path as fallback.
    let root_rels = read_rels(&mut pkg.borrow_mut(), "_rels/.rels")?;
    let pres_part = root_rels
        .first_of_type(rel_type::OFFICE_DOCUMENT)
        .and_then(|rel| path::resolve("", &rel.target).ok())
        .map(|t| t.path)
        .unwrap_or_else(|| "ppt/presentation.xml".to_string());
    let pres = pkg.borrow_mut().required_xml_part(&pres_part)?;
    let pres_rels = read_rels(&mut pkg.borrow_mut(), &rels_part_for(&pres_part))?;

    let default_text =
        cascade::parse_level_styles(pres.first_descendant(ns::P, "defaultTextStyle"));

    let slide_paths: Vec<(String, String)> = pres
        .first_descendant(ns::P, "sldIdLst")
        .map(|list| {
            list.find_all(ns::P, "sldId")
                .filter_map(|s| {
                    let slide_id = s.attr(ns::P, "id")?.to_string();
                    let rid = s.attr_qualified(ns::R, "id")?;
                    let target = pres_rels.internal_target(rid)?;
                    let part = path::resolve(&pres_part, target).ok()?.path;
                    Some((slide_id, part))
                })
                .collect()
        })
        .unwrap_or_default();
    if slide_paths.is_empty() {
        return Err(ConvertError::malformed_part(
            pres_part.clone(),
            "presentation has no slide list",
        ));
    }

    let assets = RefCell::new(AssetSink::new());
    let source = RefCell::new(PptxSource::default());
    let mut layouts: HashMap<String, LayoutInfo> = HashMap::new();
    let mut masters: HashMap<String, MasterInfo> = HashMap::new();
    let mut blocks: Vec<Block> = Vec::new();
    let mut failed = 0usize;
    let instance_counter = StdCell::new(0u64);
    // Every slide has a start anchor id so internal slide-to-slide links
    // resolve after concatenation; the anchor node is emitted only on
    // slides some link actually targets.
    let slide_anchors: HashMap<String, String> = slide_paths
        .iter()
        .enumerate()
        .map(|(i, (_, p))| (p.clone(), format!("slide-{}", i + 1)))
        .collect();
    let mut all_rels: Vec<Relationships> = Vec::with_capacity(slide_paths.len());
    for (_, p) in &slide_paths {
        all_rels.push(read_rels(&mut pkg.borrow_mut(), &rels_part_for(p))?);
    }
    let targeted: std::collections::HashSet<String> = slide_paths
        .iter()
        .zip(&all_rels)
        .flat_map(|((_, p), rels)| {
            rels.iter()
                .filter(|(_, r)| r.rel_type == SLIDE_REL && r.mode == TargetMode::Internal)
                .filter_map(move |(_, r)| path::resolve(p, &r.target).ok().map(|t| t.path))
        })
        .filter(|t| slide_anchors.contains_key(t))
        .collect();

    for (slide_index, (slide_id, slide_path)) in slide_paths.iter().enumerate() {
        let tree = match pkg.borrow_mut().optional_xml_part(slide_path)? {
            Some(t) => t,
            None => {
                log::warn!("skipping unusable slide {slide_path}");
                failed += 1;
                continue;
            }
        };
        let Some(sp_tree) = tree
            .find(ns::P, "sld")
            .and_then(|s| s.find(ns::P, "cSld"))
            .and_then(|c| c.find(ns::P, "spTree"))
        else {
            log::warn!("skipping slide {slide_path}: no shape tree");
            failed += 1;
            continue;
        };
        source.borrow_mut().push(
            slide_path,
            SourceNodeKind::Slide,
            Some(slide_id.clone()),
            None,
            vec![slide_index as u32],
            None,
        );
        let slide_rels = &all_rels[slide_index];

        let layout_path = rel_target_of_type(slide_rels, slide_path, LAYOUT_REL);
        if let Some(lp) = &layout_path
            && !layouts.contains_key(lp)
        {
            let info = load_layout(&pkg, lp)?;
            if let Some(mp) = info.master_path.clone()
                && !masters.contains_key(&mp)
            {
                let m = load_master(&pkg, &mp)?;
                masters.insert(mp, m);
            }
            layouts.insert(lp.clone(), info);
        }
        let layout = layout_path.as_ref().and_then(|lp| layouts.get(lp));
        let master = layout.and_then(|l| l.master_path.as_ref()).and_then(|mp| masters.get(mp));

        let ctx = SlideCtx {
            pkg: &pkg,
            rels: slide_rels,
            base_part: slide_path,
            assets: &assets,
            default_text: &default_text,
            layout,
            master,
            instance_counter: &instance_counter,
            slide_anchors: &slide_anchors,
            source: &source,
            slide_index: slide_index as u32,
            shape_counter: StdCell::new(0),
        };
        if targeted.contains(slide_path)
            && let Some(anchor) = slide_anchors.get(slide_path)
        {
            blocks.push(Block::Paragraph(vec![Inline::Anchor(anchor.clone())]));
        }
        parse_shapes(sp_tree, &ctx, &mut blocks)?;

        // Speaker notes, set off as a quote (fixed policy: included). The
        // tree is loaded before the `if let` so the package borrow is not
        // held across the body.
        let notes = match rel_target_of_type(slide_rels, slide_path, NOTES_REL) {
            Some(notes_path) => {
                let tree = pkg.borrow_mut().optional_xml_part(&notes_path)?;
                tree.map(|t| (notes_path, t))
            }
            None => None,
        };
        if let Some((notes_path, notes_tree)) = notes {
            source.borrow_mut().push(
                &notes_path,
                SourceNodeKind::Notes,
                Some(slide_id.clone()),
                Some("speaker notes".into()),
                vec![slide_index as u32],
                None,
            );
            let notes_rels = read_rels(&mut pkg.borrow_mut(), &rels_part_for(&notes_path))?;
            let notes_ctx = SlideCtx {
                rels: &notes_rels,
                base_part: &notes_path,
                layout: None,
                master: None,
                ..ctx
            };
            let mut notes_blocks = Vec::new();
            for sp in notes_tree.descendants(ns::P, "sp") {
                // Keep note text bodies (real producers use a body
                // placeholder; LibreOffice writes plain text boxes) but skip
                // the slide-image and chrome placeholders.
                let placeholder = shape_placeholder(sp);
                let ph_type = placeholder.map(|ph| ph.attr(ns::P, "type").unwrap_or("body"));
                if matches!(ph_type, Some("sldImg" | "sldNum" | "hdr" | "ftr" | "dt")) {
                    continue;
                }
                if let Some(tx) = sp.find(ns::P, "txBody") {
                    let shape = record_shape(sp, &notes_ctx, None, placeholder);
                    let text_body = record_text_body(&notes_ctx, &shape, 0);
                    parse_text_body(tx, &notes_ctx, None, &text_body, &mut notes_blocks)?;
                }
            }
            if !notes_blocks.is_empty() {
                blocks.push(Block::BlockQuote(notes_blocks));
            }
        }
    }
    if failed == slide_paths.len() {
        return Err(ConvertError::malformed("no slide in the presentation could be read"));
    }

    let assets = std::mem::take(&mut assets.borrow_mut().assets);
    {
        // The package is still open, and its index already names every part;
        // a second archive open would re-parse the central directory.
        let pkg = pkg.borrow();
        let mut source = source.borrow_mut();
        for (index, part) in pkg.part_names() {
            if part.starts_with("ppt/embeddings/") {
                source.push(
                    part,
                    SourceNodeKind::PackagePart,
                    Some(part.into()),
                    Some("embedded package".into()),
                    vec![index as u32],
                    None,
                );
            }
        }
    }
    let source = std::mem::take(&mut source.borrow_mut().map);
    Ok(DocumentWithSource { document: Document { blocks, notes: Vec::new(), assets }, source })
}

fn rel_target_of_type(rels: &Relationships, base: &str, rel_type: &str) -> Option<String> {
    // first_of_type picks the lowest id, so duplicate relationships resolve
    // deterministically.
    rels.first_of_type(rel_type)
        .and_then(|rel| path::resolve(base, &rel.target).ok())
        .map(|t| t.path)
}

fn load_layout(pkg: &RefCell<Package>, layout_path: &str) -> Result<LayoutInfo, ConvertError> {
    let placeholders = match pkg.borrow_mut().optional_xml_part(layout_path)? {
        Some(tree) => tree
            .first_descendant(ns::P, "spTree")
            .map(cascade::collect_placeholders)
            .unwrap_or_default(),
        None => Vec::new(),
    };
    let rels = read_rels(&mut pkg.borrow_mut(), &rels_part_for(layout_path))?;
    let master_path = rel_target_of_type(&rels, layout_path, MASTER_REL);
    Ok(LayoutInfo { placeholders, master_path })
}

fn load_master(pkg: &RefCell<Package>, master_path: &str) -> Result<MasterInfo, ConvertError> {
    let mut info = MasterInfo {
        title: LevelStyle::default(),
        body: LevelStyle::default(),
        other: LevelStyle::default(),
        placeholders: Vec::new(),
    };
    if let Some(tree) = pkg.borrow_mut().optional_xml_part(master_path)? {
        if let Some(tx_styles) = tree.first_descendant(ns::P, "txStyles") {
            info.title = cascade::parse_level_styles(tx_styles.find(ns::P, "titleStyle"));
            info.body = cascade::parse_level_styles(tx_styles.find(ns::P, "bodyStyle"));
            info.other = cascade::parse_level_styles(tx_styles.find(ns::P, "otherStyle"));
        }
        if let Some(sp_tree) = tree.first_descendant(ns::P, "spTree") {
            info.placeholders = cascade::collect_placeholders(sp_tree);
        }
    }
    Ok(info)
}

struct SlideCtx<'a, 'b> {
    pkg: &'b RefCell<Package<'a>>,
    rels: &'b Relationships,
    base_part: &'b str,
    assets: &'b RefCell<AssetSink>,
    default_text: &'b LevelStyle,
    layout: Option<&'b LayoutInfo>,
    master: Option<&'b MasterInfo>,
    /// Per-text-body list instance ids, unique document-wide.
    instance_counter: &'b StdCell<u64>,
    /// Slide part path -> the slide's start anchor id, for internal
    /// slide-to-slide links.
    slide_anchors: &'b HashMap<String, String>,
    source: &'b RefCell<PptxSource>,
    slide_index: u32,
    shape_counter: StdCell<u32>,
}

impl SlideCtx<'_, '_> {
    /// Slide-to-slide relationships become anchor links to the target
    /// slide's start anchor; everything else classifies as usual.
    fn link_target(&self, rel: &crate::package::relationships::Relationship) -> LinkTarget {
        if rel.mode == TargetMode::Internal
            && let Ok(t) = path::resolve(self.base_part, &rel.target)
            && let Some(anchor) = self.slide_anchors.get(&t.path)
        {
            return LinkTarget::Anchor(anchor.clone());
        }
        classify_rel_target(rel.mode == TargetMode::External, &rel.target)
    }

    /// Fold the cascade for a paragraph, outermost first.
    fn base_props(&self, ph: Option<&PhInfo>, shape_styles: &LevelStyle, lvl: usize) -> TextProps {
        let mut props = self.default_text.level(lvl);
        if let Some(master) = self.master {
            let class_style = match ph.map(|p| cascade::title_class(&p.ph_type)) {
                Some(TitleClass::Title) => &master.title,
                Some(TitleClass::Body) => &master.body,
                None => &master.other,
            };
            props = props.merge(class_style.level(lvl));
            if let Some(ph) = ph
                && let Some(hit) =
                    cascade::match_placeholder(&master.placeholders, &ph.ph_type, ph.idx.as_deref())
            {
                props = props.merge(hit.styles.level(lvl));
            }
        }
        if let Some(layout) = self.layout
            && let Some(ph) = ph
            && let Some(hit) =
                cascade::match_placeholder(&layout.placeholders, &ph.ph_type, ph.idx.as_deref())
        {
            props = props.merge(hit.styles.level(lvl));
        }
        props.merge(shape_styles.level(lvl))
    }

    /// Load an internal relationship target's bytes, resolved against this
    /// part. Failures degrade (log + `None`) per the unified policy;
    /// resource-limit errors always propagate.
    fn rel_part(&self, rel_id: &str) -> Result<Option<RelTarget>, ConvertError> {
        rel_target_bytes(self.pkg, self.rels, self.base_part, rel_id)
    }
}

struct PhInfo {
    ph_type: String,
    idx: Option<String>,
}

impl PhInfo {
    /// The placeholder identity a resolved `p:ph` carries. Absent `type`
    /// means `body`, per ST_PlaceholderType's default.
    fn of(ph: &Element) -> PhInfo {
        PhInfo {
            ph_type: ph.attr(ns::P, "type").unwrap_or("body").to_string(),
            idx: ph.attr(ns::P, "idx").map(str::to_string),
        }
    }
}

/// A shape's `p:ph` marker. Resolved once per shape and passed down, because
/// each of the three consumers - the evidence record, the skip rule, and the
/// style cascade - would otherwise repeat the same walk.
///
/// Placeholder markers live in a shape's non-visual properties. A text body
/// holds only DrawingML, so it can never carry one, and the walk prunes every
/// `txBody` subtree: without that, a shape with no placeholder - every plain
/// text box, every table cell - costs a traversal of all its runs and text
/// nodes to learn it has none.
fn shape_placeholder(shape: &Element) -> Option<&Element> {
    let mut stack: Vec<&Element> = shape.child_elems().collect();
    stack.reverse();
    while let Some(elem) = stack.pop() {
        if elem.is(ns::P, "ph") {
            return Some(elem);
        }
        if elem.local == "txBody" {
            continue;
        }
        let start = stack.len();
        stack.extend(elem.child_elems());
        stack[start..].reverse();
    }
    None
}

fn parse_shapes(
    parent: &Element,
    ctx: &SlideCtx,
    blocks: &mut Vec<Block>,
) -> Result<(), ConvertError> {
    parse_shapes_in_group(parent, ctx, blocks, None)
}

#[derive(Clone, Copy)]
struct GroupCoordinates {
    outer: PptxTransform,
    child: PptxTransform,
}

fn parse_shapes_in_group(
    parent: &Element,
    ctx: &SlideCtx,
    blocks: &mut Vec<Block>,
    group: Option<GroupCoordinates>,
) -> Result<(), ConvertError> {
    for child in parent.child_elems() {
        if child.is(ns::MC, "AlternateContent") {
            if let Some(branch) = crate::shared::mc::alternate_branch(child, SUPPORTED_NS) {
                parse_shapes_in_group(branch, ctx, blocks, group)?;
            }
            continue;
        }
        if child.ns.as_deref().is_none_or(|n| n != ns::P) {
            continue;
        }
        match child.local.as_str() {
            // Connector shapes carry the same `p:txBody` as plain shapes.
            "sp" | "cxnSp" => {
                let ph = shape_placeholder(child);
                let shape = record_shape(child, ctx, group, ph);
                parse_shape(child, ctx, &shape, ph, blocks)?;
            }
            "grpSp" => {
                record_shape(child, ctx, group, shape_placeholder(child));
                let nested = shape_resolved_transform(shape_native_transform(child), group)
                    .zip(
                        child
                            .find(ns::P, "grpSpPr")
                            .and_then(|v| v.find(ns::A, "xfrm"))
                            .and_then(group_child_transform),
                    )
                    .map(|(outer, child)| GroupCoordinates { outer, child });
                parse_shapes_in_group(child, ctx, blocks, nested)?;
            }
            "graphicFrame" => {
                let shape = record_shape(child, ctx, group, shape_placeholder(child));
                parse_graphic_frame(child, ctx, &shape, blocks)?;
            }
            "pic" => {
                let shape = record_shape(child, ctx, group, shape_placeholder(child));
                let descr = child
                    .first_descendant(ns::P, "cNvPr")
                    .and_then(|p| p.attr(ns::P, "descr"))
                    .map(clean_text)
                    .unwrap_or_default();
                let rid = child.first_descendant(ns::A, "blip").and_then(|b| {
                    b.attr_qualified(ns::R, "embed").or_else(|| b.attr_qualified(ns::R, "link"))
                });
                if let Some(rid) = rid {
                    let mut image_path = shape.path.clone();
                    image_path.push(0);
                    let mut source = ctx.source.borrow_mut();
                    source.push(
                        ctx.base_part,
                        SourceNodeKind::Image,
                        shape.native_id.clone(),
                        shape.native_name.clone(),
                        image_path,
                        None,
                    );
                    source.map.nodes.last_mut().unwrap().metadata =
                        Some(SourceMetadata::PptxImage {
                            relationship_id: rid.to_string(),
                            embedded: child
                                .first_descendant(ns::A, "blip")
                                .and_then(|b| b.attr_qualified(ns::R, "embed"))
                                .is_some(),
                            media_part: ctx
                                .rels
                                .internal_target(rid)
                                .and_then(|target| path::resolve(ctx.base_part, target).ok())
                                .map(|target| target.path),
                        });
                }
                // External-mode targets (`r:link`) become external image
                // sources; embedded targets are retained as assets.
                let source = match rid {
                    Some(rid) => crate::shared::assets::rel_image_source(
                        ctx.pkg,
                        ctx.rels,
                        ctx.base_part,
                        ctx.assets,
                        rid,
                    )?,
                    None => None,
                };
                if source.is_some() || !descr.trim().is_empty() {
                    blocks.push(Block::Paragraph(vec![Inline::Image {
                        alt: descr,
                        source: source.unwrap_or(ImageSource::Unavailable),
                    }]));
                }
            }
            _ => {}
        }
    }
    Ok(())
}

fn record_shape(
    shape: &Element,
    ctx: &SlideCtx,
    group: Option<GroupCoordinates>,
    placeholder: Option<&Element>,
) -> SourceLocator {
    let order = ctx.shape_counter.get();
    ctx.shape_counter.set(order + 1);
    let c_nv_pr = shape.first_descendant(ns::P, "cNvPr");
    let locator = ctx.source.borrow_mut().push(
        ctx.base_part,
        SourceNodeKind::Shape,
        c_nv_pr.and_then(|node| node.attr(ns::P, "id")).map(str::to_string),
        c_nv_pr.and_then(|node| node.attr(ns::P, "name")).map(str::to_string),
        vec![ctx.slide_index, order],
        None,
    );
    let sp_pr = shape.find(ns::P, "spPr");
    let transform = shape_native_transform(shape);
    let fill = sp_pr
        .and_then(|v| {
            v.child_elems().find(|e| {
                matches!(
                    e.local.as_str(),
                    "noFill" | "solidFill" | "gradFill" | "blipFill" | "pattFill" | "grpFill"
                )
            })
        })
        .map(native_element);
    let preset_geometry = sp_pr
        .and_then(|v| v.find(ns::A, "prstGeom"))
        .and_then(|v| v.attr(ns::A, "prst"))
        .map(str::to_string);
    ctx.source.borrow_mut().map.nodes.last_mut().unwrap().metadata =
        Some(SourceMetadata::PptxShape(PptxShapeSource {
            kind: shape.local.clone(),
            transform,
            slide_transform: shape_resolved_transform(transform, group),
            fill,
            preset_geometry,
            placeholder_type: placeholder.and_then(|v| v.attr(ns::P, "type")).map(str::to_string),
            placeholder_index: placeholder.and_then(|v| v.attr(ns::P, "idx")).map(str::to_string),
        }));
    locator
}

fn shape_native_transform(shape: &Element) -> Option<PptxTransform> {
    shape
        .find(ns::P, "spPr")
        .and_then(|v| v.find(ns::A, "xfrm"))
        .or_else(|| shape.find(ns::P, "xfrm"))
        .or_else(|| shape.find(ns::P, "grpSpPr").and_then(|v| v.find(ns::A, "xfrm")))
        .and_then(shape_transform)
}

fn group_child_transform(xfrm: &Element) -> Option<PptxTransform> {
    let off = xfrm.find(ns::A, "chOff")?;
    let ext = xfrm.find(ns::A, "chExt")?;
    Some(PptxTransform {
        x: off.attr(ns::A, "x")?.parse().ok()?,
        y: off.attr(ns::A, "y")?.parse().ok()?,
        cx: ext.attr(ns::A, "cx")?.parse().ok()?,
        cy: ext.attr(ns::A, "cy")?.parse().ok()?,
    })
}

fn shape_resolved_transform(
    value: Option<PptxTransform>,
    group: Option<GroupCoordinates>,
) -> Option<PptxTransform> {
    let value = value?;
    let Some(group) = group else { return Some(value) };
    if group.child.cx == 0 || group.child.cy == 0 {
        return Some(value);
    }
    Some(PptxTransform {
        x: group.outer.x + (value.x - group.child.x) * group.outer.cx / group.child.cx,
        y: group.outer.y + (value.y - group.child.y) * group.outer.cy / group.child.cy,
        cx: value.cx * group.outer.cx / group.child.cx,
        cy: value.cy * group.outer.cy / group.child.cy,
    })
}

fn shape_transform(xfrm: &Element) -> Option<PptxTransform> {
    let off = xfrm.find(ns::A, "off")?;
    let ext = xfrm.find(ns::A, "ext")?;
    Some(PptxTransform {
        x: off.attr(ns::A, "x")?.parse().ok()?,
        y: off.attr(ns::A, "y")?.parse().ok()?,
        cx: ext.attr(ns::A, "cx")?.parse().ok()?,
        cy: ext.attr(ns::A, "cy")?.parse().ok()?,
    })
}

fn record_text_body(ctx: &SlideCtx, shape: &SourceLocator, body_index: u32) -> SourceLocator {
    let mut path = shape.path.clone();
    path.push(body_index);
    ctx.source.borrow_mut().push(
        ctx.base_part,
        SourceNodeKind::TextBody,
        shape.native_id.clone(),
        shape.native_name.clone(),
        path,
        None,
    )
}

fn parse_shape(
    sp: &Element,
    ctx: &SlideCtx,
    shape: &SourceLocator,
    placeholder: Option<&Element>,
    blocks: &mut Vec<Block>,
) -> Result<(), ConvertError> {
    let ph = placeholder.map(PhInfo::of);
    if let Some(ph) = &ph
        && matches!(ph.ph_type.as_str(), "sldNum" | "dt" | "ftr")
    {
        ctx.source.borrow_mut().loss(shape, SourceLossKind::Skipped, &ph.ph_type);
        return Ok(());
    }
    let Some(tx) = sp.find(ns::P, "txBody") else {
        return Ok(());
    };
    let text_body = record_text_body(ctx, shape, 0);
    // Titles get heading semantics but keep their shape-order position.
    if ph.as_ref().is_some_and(|p| cascade::title_class(&p.ph_type) == TitleClass::Title) {
        push_title_heading(tx, ctx, ph.as_ref(), &text_body, blocks)?;
    } else {
        parse_text_body(tx, ctx, ph.as_ref(), &text_body, blocks)?;
    }
    Ok(())
}

/// Collapse a title placeholder's paragraphs into one slide heading. Runs
/// resolve through the full cascade like body text.
fn push_title_heading(
    tx: &Element,
    ctx: &SlideCtx,
    ph: Option<&PhInfo>,
    text_body: &SourceLocator,
    blocks: &mut Vec<Block>,
) -> Result<(), ConvertError> {
    let shape_styles = cascade::parse_level_styles(tx.find(ns::A, "lstStyle"));
    let mut inlines: Vec<Inline> = Vec::new();
    for (paragraph_index, p) in tx.find_all(ns::A, "p").enumerate() {
        let ppr = p.find(ns::A, "pPr");
        let lvl: usize =
            ppr.and_then(|pr| pr.attr(ns::A, "lvl")).and_then(|v| v.parse().ok()).unwrap_or(0);
        let mut props = ctx.base_props(ph, &shape_styles, lvl);
        if let Some(ppr) = ppr {
            props = props.merge(cascade::paragraph_props(ppr));
        }
        let base = props.delta.resolve();
        let paragraph = record_paragraph(
            ctx,
            text_body,
            paragraph_index as u32,
            native_paragraph_text(p),
            p.find(ns::A, "pPr").map(native_element),
        );
        let mut para = parse_para_inlines(p, ctx, base, &paragraph);
        if inlines_are_empty(&para) {
            continue;
        }
        rebase_emphasis(&mut para, base);
        if !inlines.is_empty() {
            inlines.push(Inline::LineBreak);
        }
        inlines.extend(para);
    }
    if !inlines_are_empty(&inlines) {
        let anchor = Some(crate::model::inlines_to_plain_text(&inlines));
        blocks.push(Block::Heading { level: 2, anchor, content: inlines });
    }
    Ok(())
}

fn parse_text_body(
    tx: &Element,
    ctx: &SlideCtx,
    ph: Option<&PhInfo>,
    text_body: &SourceLocator,
    blocks: &mut Vec<Block>,
) -> Result<(), ConvertError> {
    let shape_styles = cascade::parse_level_styles(tx.find(ns::A, "lstStyle"));
    let instance = {
        let id = ctx.instance_counter.get() + 1;
        ctx.instance_counter.set(id);
        id
    };
    let mut counters = [0u64; cascade::LEVELS];
    let mut started = [false; cascade::LEVELS];
    let mut list_run: Vec<ListEntry> = Vec::new();

    for (paragraph_index, p) in tx.find_all(ns::A, "p").enumerate() {
        let ppr = p.find(ns::A, "pPr");
        let lvl: usize =
            ppr.and_then(|pr| pr.attr(ns::A, "lvl")).and_then(|v| v.parse().ok()).unwrap_or(0);
        let mut props = ctx.base_props(ph, &shape_styles, lvl);
        if let Some(ppr) = ppr {
            props = props.merge(cascade::paragraph_props(ppr));
        }
        let base = props.delta.resolve();
        let paragraph = record_paragraph(
            ctx,
            text_body,
            paragraph_index as u32,
            native_paragraph_text(p),
            p.find(ns::A, "pPr").map(native_element),
        );
        let inlines = parse_para_inlines(p, ctx, base, &paragraph);
        if inlines_are_empty(&inlines) {
            flush_list(blocks, &mut list_run);
            continue;
        }
        match props.bullet {
            Bullet::AutoNum { marker, start, wrap } => {
                let lvl_idx = lvl.min(cascade::LEVELS - 1);
                let number = if started[lvl_idx] {
                    counters[lvl_idx].saturating_add(1)
                } else {
                    started[lvl_idx] = true;
                    start
                };
                counters[lvl_idx] = number;
                for deeper in started.iter_mut().skip(lvl_idx + 1) {
                    *deeper = false;
                }
                list_run.push(ListEntry {
                    level: lvl,
                    key: ListKey { instance, marker },
                    number,
                    label: wrap.label(marker, number),
                    blocks: vec![Block::Paragraph(inlines)],
                });
            }
            Bullet::Char => list_run.push(ListEntry {
                level: lvl,
                key: ListKey { instance, marker: MarkerKind::Bullet },
                number: 0,
                label: None,
                blocks: vec![Block::Paragraph(inlines)],
            }),
            Bullet::None | Bullet::Inherit => {
                flush_list(blocks, &mut list_run);
                match math_lines(&inlines) {
                    Some(lines) => blocks.extend(lines.into_iter().map(Block::Math)),
                    None => blocks.push(Block::Paragraph(inlines)),
                }
            }
        }
    }
    flush_list(blocks, &mut list_run);
    Ok(())
}

fn record_paragraph(
    ctx: &SlideCtx,
    text_body: &SourceLocator,
    paragraph_index: u32,
    original_text: String,
    properties: Option<NativeElement>,
) -> SourceLocator {
    let mut path = text_body.path.clone();
    path.push(paragraph_index);
    let mut source = ctx.source.borrow_mut();
    let locator = source.push(
        ctx.base_part,
        SourceNodeKind::Paragraph,
        text_body.native_id.clone(),
        text_body.native_name.clone(),
        path,
        Some(original_text),
    );
    source.map.nodes.last_mut().unwrap().metadata =
        Some(SourceMetadata::PptxParagraph { properties });
    locator
}

fn native_paragraph_text(paragraph: &Element) -> String {
    paragraph
        .child_elems()
        .filter(|child| child.is(ns::A, "r"))
        .filter_map(|child| child.find(ns::A, "t"))
        .map(Element::text)
        .collect()
}

fn parse_para_inlines(
    p: &Element,
    ctx: &SlideCtx,
    base: Style,
    paragraph: &SourceLocator,
) -> Vec<Inline> {
    let mut out: Vec<Inline> = Vec::new();
    let mut run_index = 0u32;
    let mut normalized_offset = 0u32;
    for child in p.child_elems() {
        if child.is(ns::A14, "m") {
            let para = child.find(ns::M, "oMathPara").unwrap_or(child);
            for (i, tex) in omath_para_to_tex(para).into_iter().enumerate() {
                if i > 0 {
                    out.push(Inline::LineBreak);
                }
                out.push(Inline::Math(tex));
            }
            continue;
        }
        if child.ns.as_deref().is_none_or(|n| n != ns::A) {
            continue;
        }
        match child.local.as_str() {
            "r" => {
                let rpr = child.find(ns::A, "rPr");
                let original_text = child.find(ns::A, "t").map(|t| t.text()).unwrap_or_default();
                let mut run_path = paragraph.path.clone();
                run_path.push(run_index);
                run_index += 1;
                let mut source = ctx.source.borrow_mut();
                let run_locator = source.push(
                    ctx.base_part,
                    SourceNodeKind::Run,
                    child.attr(ns::A, "id").map(str::to_string),
                    None,
                    run_path,
                    Some(original_text.clone()),
                );
                source.map.nodes.last_mut().unwrap().metadata =
                    Some(SourceMetadata::PptxRun { properties: rpr.map(native_element) });
                let text = clean_text(&original_text);
                if text.is_empty() {
                    continue;
                }
                let start = normalized_offset;
                normalized_offset += text.len() as u32;
                source.map.projections.push(TextProjection {
                    target: NormalizedTextRange {
                        paragraph: paragraph.clone(),
                        role: NormalizedTextRole::Content,
                        start,
                        end: normalized_offset,
                    },
                    origin: ProjectionOrigin::Direct { source: run_locator },
                });
                let style = match rpr {
                    Some(rpr) => cascade::rpr_delta(rpr).apply(base),
                    None => base,
                };
                let inline = Inline::Text { text, style };
                let target = rpr
                    .and_then(|r| r.find(ns::A, "hlinkClick"))
                    .and_then(|h| h.attr_qualified(ns::R, "id"))
                    .and_then(|rid| ctx.rels.get(rid))
                    .map(|rel| ctx.link_target(rel));
                match target {
                    Some(target) => out.push(Inline::Link { content: vec![inline], target }),
                    None => out.push(inline),
                }
            }
            "br" => {
                out.push(Inline::LineBreak);
                normalized_offset += 1;
            }
            _ => {}
        }
    }
    out
}

fn native_element(element: &Element) -> NativeElement {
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

fn parse_graphic_frame(
    frame: &Element,
    ctx: &SlideCtx,
    shape: &SourceLocator,
    blocks: &mut Vec<Block>,
) -> Result<(), ConvertError> {
    if let Some(tbl) = frame.first_descendant(ns::A, "tbl") {
        parse_table(tbl, ctx, shape, blocks)?;
        return Ok(());
    }
    // Embedded OLE objects: retain identity, media type, and payload.
    if let Some(ole) = frame.first_descendant(ns::P, "oleObj") {
        let prog_id = ole.attr(ns::P, "progId").unwrap_or("object");
        let name = ole.attr(ns::P, "name").unwrap_or("").trim();
        let alt =
            if name.is_empty() { format!("Embedded object: {prog_id}") } else { name.to_string() };
        let source = match ole.attr_qualified(ns::R, "id") {
            Some(rid) => match ctx.rel_part(rid)? {
                Some((part, bytes)) => Some(ImageSource::Asset(ctx.assets.borrow_mut().add(
                    "application/vnd.ms-ole-object".into(),
                    part,
                    &bytes,
                )?)),
                None => None,
            },
            None => None,
        };
        blocks.push(Block::Paragraph(vec![Inline::Image {
            alt,
            source: source.unwrap_or(ImageSource::Unavailable),
        }]));
        return Ok(());
    }
    if let Some(chart_ref) = frame.first_descendant(ns::CHART, "chart")
        && let Some(rid) = chart_ref.attr_qualified(ns::R, "id")
        && let Some((part, bytes)) = ctx.rel_part(rid)?
    {
        let xml = std::str::from_utf8(&bytes).unwrap_or("");
        ctx.source.borrow_mut().push(
            &part,
            SourceNodeKind::Chart,
            Some(part.rsplit('/').next().unwrap_or(&part).to_string()),
            shape.native_name.clone(),
            shape.path.clone(),
            None,
        );
        ctx.source.borrow_mut().map.nodes.last_mut().unwrap().metadata =
            Some(SourceMetadata::PptxChart {
                chart_type: [
                    "barChart",
                    "bar3DChart",
                    "lineChart",
                    "line3DChart",
                    "pieChart",
                    "pie3DChart",
                    "doughnutChart",
                    "areaChart",
                    "area3DChart",
                    "radarChart",
                    "ofPieChart",
                ]
                .into_iter()
                .find(|name| xml.contains(&format!("<c:{name}")))
                .unwrap_or("")
                .to_string(),
                category_count: xml
                    .split("<c:cat>")
                    .nth(1)
                    .and_then(|rest| rest.split("</c:cat>").next())
                    .map(|cat| cat.matches("<c:pt ").count() as u32)
                    .unwrap_or(0),
                series_count: xml.matches("<c:ser>").count() as u32,
            });
        match parse_xml(&bytes) {
            Ok(root) => blocks.extend(crate::shared::drawingml::chart_blocks(&root)),
            Err(e) if e.is_fatal() => return Err(e),
            Err(e) => log::warn!("skipping corrupt chart part {part}: {e}"),
        }
        return Ok(());
    }
    if let Some(rel_ids) = frame.first_descendant(ns::DGM, "relIds")
        && let Some(rid) = rel_ids.attr_qualified(ns::R, "dm")
        && let Some((part, bytes)) = ctx.rel_part(rid)?
    {
        match parse_xml(&bytes) {
            Ok(root) => blocks.extend(crate::shared::drawingml::diagram_blocks(&root)),
            Err(e) if e.is_fatal() => return Err(e),
            Err(e) => log::warn!("skipping corrupt diagram part {part}: {e}"),
        }
    }
    Ok(())
}

/// DrawingML slide table: origins carry `gridSpan`/`rowSpan`; merged
/// continuation cells (`hMerge`/`vMerge`) consume covered positions.
fn parse_table(
    tbl: &Element,
    ctx: &SlideCtx,
    shape: &SourceLocator,
    blocks: &mut Vec<Block>,
) -> Result<(), ConvertError> {
    let header_rows = usize::from(
        tbl.find(ns::A, "tblPr")
            .is_some_and(|p| matches!(p.attr(ns::A, "firstRow"), Some("1") | Some("true"))),
    );
    let mut builder = GridBuilder::new();
    let mut body_index = 0u32;
    for tr in tbl.find_all(ns::A, "tr") {
        builder.next_row();
        for tc in tr.find_all(ns::A, "tc") {
            let merged = matches!(tc.attr(ns::A, "hMerge"), Some("1") | Some("true"))
                || matches!(tc.attr(ns::A, "vMerge"), Some("1") | Some("true"));
            if merged {
                builder.covered();
                continue;
            }
            let col_span: u32 =
                tc.attr(ns::A, "gridSpan").and_then(|v| v.parse().ok()).unwrap_or(1).max(1);
            let row_span: u32 =
                tc.attr(ns::A, "rowSpan").and_then(|v| v.parse().ok()).unwrap_or(1).max(1);
            let mut cell_blocks = Vec::new();
            if let Some(tx) = tc.find(ns::A, "txBody") {
                let text_body = record_text_body(ctx, shape, body_index);
                body_index += 1;
                parse_text_body(tx, ctx, None, &text_body, &mut cell_blocks)?;
            }
            builder.place(Cell::spanning(cell_blocks, col_span, row_span))?;
        }
    }
    let mut table = builder.finish(TableKind::Data);
    if table.grid.is_empty() {
        return Ok(());
    }
    table.header_rows = resolve_header_rows(&table, header_rows);
    blocks.push(Block::Table(table));
    Ok(())
}

#[cfg(test)]
mod tests {
    use super::*;
    use std::io::{Cursor, Write};

    fn pptx(slide: &str) -> Vec<u8> {
        let presentation = r#"<p:presentation
            xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"
            xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
            <p:sldIdLst><p:sldId id="407" r:id="rId7"/></p:sldIdLst>
        </p:presentation>"#;
        let rels = r#"<Relationships
            xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
            <Relationship Id="rId7"
                Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide"
                Target="slides/custom.xml"/>
        </Relationships>"#;
        let mut writer = zip::ZipWriter::new(Cursor::new(Vec::new()));
        let options = zip::write::SimpleFileOptions::default();
        for (name, body) in [
            ("ppt/presentation.xml", presentation),
            ("ppt/_rels/presentation.xml.rels", rels),
            ("ppt/slides/custom.xml", slide),
        ] {
            writer.start_file(name, options).unwrap();
            writer.write_all(body.as_bytes()).unwrap();
        }
        writer.finish().unwrap().into_inner()
    }

    #[test]
    fn native_evidence_retains_pptx_slide_shape_text_body_paragraph_and_runs() {
        let slide = r#"<p:sld
            xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"
            xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
            <p:cSld><p:spTree><p:sp>
                <p:nvSpPr><p:cNvPr id="12" name="Customer title"/></p:nvSpPr>
                <p:txBody><a:bodyPr/><a:lstStyle/>
                    <a:p>
                        <a:r><a:t xml:space="preserve"> First </a:t></a:r>
                        <a:r><a:t>second</a:t></a:r>
                    </a:p>
                    <a:p><a:r><a:t>third</a:t></a:r></a:p>
                </p:txBody>
            </p:sp></p:spTree></p:cSld>
        </p:sld>"#;
        let parsed = parse_with_source(&pptx(slide)).unwrap();
        let nodes = &parsed.source.nodes;

        assert_eq!(nodes.len(), 8);
        assert_eq!(nodes[0].locator.kind, SourceNodeKind::Slide);
        assert_eq!(nodes[0].locator.part, "ppt/slides/custom.xml");
        assert_eq!(nodes[0].locator.native_id.as_deref(), Some("407"));
        assert_eq!(nodes[0].locator.path, [0]);

        assert_eq!(nodes[1].locator.kind, SourceNodeKind::Shape);
        assert_eq!(nodes[1].locator.native_id.as_deref(), Some("12"));
        assert_eq!(nodes[1].locator.native_name.as_deref(), Some("Customer title"));
        assert_eq!(nodes[1].locator.path, [0, 0]);

        assert_eq!(nodes[2].locator.kind, SourceNodeKind::TextBody);
        assert_eq!(nodes[2].locator.path, [0, 0, 0]);
        assert_eq!(nodes[3].locator.kind, SourceNodeKind::Paragraph);
        assert_eq!(nodes[3].locator.path, [0, 0, 0, 0]);
        assert_eq!(nodes[3].text.as_deref(), Some(" First second"));
        assert_eq!(nodes[4].locator.kind, SourceNodeKind::Run);
        assert_eq!(nodes[4].locator.path, [0, 0, 0, 0, 0]);
        assert_eq!(nodes[4].text.as_deref(), Some(" First "));
        assert_eq!(nodes[5].locator.path, [0, 0, 0, 0, 1]);
        assert_eq!(nodes[5].text.as_deref(), Some("second"));
        assert_eq!(nodes[6].locator.kind, SourceNodeKind::Paragraph);
        assert_eq!(nodes[6].locator.path, [0, 0, 0, 1]);
        assert_eq!(nodes[7].text.as_deref(), Some("third"));
    }

    #[test]
    fn native_pptx_evidence_is_deterministic_and_normalized_parse_is_unchanged() {
        let slide = r#"<p:sld
            xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"
            xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
            <p:cSld><p:spTree><p:sp>
                <p:nvSpPr><p:cNvPr id="2" name="Body"/></p:nvSpPr>
                <p:txBody><a:p><a:r><a:t>hello</a:t></a:r></a:p></p:txBody>
            </p:sp></p:spTree></p:cSld>
        </p:sld>"#;
        let bytes = pptx(slide);
        let first = parse_with_source(&bytes).unwrap();
        let second = parse_with_source(&bytes).unwrap();
        let ordinary = parse(&bytes).unwrap();

        let first_locators: Vec<_> =
            first.source.nodes.iter().map(|node| node.locator.clone()).collect();
        let second_locators: Vec<_> =
            second.source.nodes.iter().map(|node| node.locator.clone()).collect();
        assert_eq!(first_locators, second_locators);
        assert_eq!(format!("{:?}", first.document), format!("{:?}", ordinary));
    }
}
