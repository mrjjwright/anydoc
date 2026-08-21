//! Typed PowerPoint inspection and comparison used by Glinda production work.

use crate::error::ConvertError;
use crate::model::{SourceLocator, SourceNodeKind};
use crate::package::path;
use crate::package::relationships::rels_part_for;
use crate::package::xml::{Element, ns, parse_xml};
use crate::presentation::archive_parts;
use crate::{Format, to_document_with_source};
use std::collections::BTreeMap;

#[derive(Debug, Clone, PartialEq)]
#[allow(missing_docs)]
pub struct PptxProductionMetrics {
    pub file_name: String,
    pub total_slides: u32,
    pub hidden_slides: u32,
    pub slide_word_count: u32,
    pub notes_word_count: u32,
    pub total_word_count: u32,
    pub text_box_count: u32,
    pub table_count: u32,
    pub chart_count: u32,
    pub image_count: u32,
    pub unique_fonts: Vec<String>,
    pub non_theme_fonts: Vec<String>,
    pub animations_present: bool,
    pub hyperlink_count: u32,
    pub interactive_present: bool,
    pub video_count: u32,
    pub audio_count: u32,
    pub media_count: u32,
    pub transition_count: u32,
    pub slide_width_emu: i64,
    pub slide_height_emu: i64,
    pub aspect_ratio: f64,
    pub small_font_run_count: u32,
    pub dense_slide_count: u32,
    pub slides: Vec<PptxSlideProductionMetrics>,
}

#[derive(Debug, Clone, PartialEq)]
#[allow(missing_docs)]
pub struct PptxSlideProductionMetrics {
    pub slide_number: u32,
    pub locator: SourceLocator,
    pub hidden: bool,
    pub word_count: u32,
    pub notes_word_count: u32,
    pub text_box_count: u32,
    pub table_count: u32,
    pub chart_count: u32,
    pub image_count: u32,
    pub hyperlink_count: u32,
    pub video_count: u32,
    pub audio_count: u32,
    pub media_count: u32,
    pub transition_count: u32,
    pub animations_present: bool,
    pub small_font_run_count: u32,
    pub dense: bool,
}

#[derive(Debug, Clone, PartialEq, Eq)]
#[allow(missing_docs)]
pub struct PptxSlideSnapshot {
    pub slide_number: u32,
    pub locator: SourceLocator,
    pub text: String,
    pub notes: String,
    pub shape_count: u32,
    pub text_box_count: u32,
    pub table_count: u32,
    pub chart_count: u32,
    pub image_count: u32,
    pub hyperlink_count: u32,
    pub video_count: u32,
    pub audio_count: u32,
    pub media_count: u32,
    pub text_blocks: Vec<String>,
    pub hyperlink_targets: Vec<String>,
    pub image_fingerprints: Vec<String>,
    pub chart_fingerprints: Vec<String>,
    pub table_fingerprints: Vec<String>,
}

#[derive(Debug, Clone, PartialEq, Eq)]
#[allow(missing_docs)]
pub struct PptxSlideChange {
    pub kind: String,
    pub label: String,
    pub original: String,
    pub revised: String,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
#[allow(missing_docs)]
pub enum PptxSlideStatus {
    Unchanged,
    Changed,
    Added,
    Removed,
}

#[derive(Debug, Clone, PartialEq, Eq)]
#[allow(missing_docs)]
pub struct PptxSlideDiff {
    pub slide_number: u32,
    pub status: PptxSlideStatus,
    pub changes: Vec<PptxSlideChange>,
    pub original: Option<PptxSlideSnapshot>,
    pub revised: Option<PptxSlideSnapshot>,
}

#[derive(Debug, Clone, PartialEq, Eq)]
#[allow(missing_docs)]
pub struct PptxComparison {
    pub original_file_name: String,
    pub revised_file_name: String,
    pub original_slide_count: u32,
    pub revised_slide_count: u32,
    pub compared_slide_count: u32,
    pub added_slides: u32,
    pub removed_slides: u32,
    pub changed_slides: u32,
    pub change_count: u32,
    pub slides: Vec<PptxSlideDiff>,
}

fn count_words(value: &str) -> u32 {
    value.split_whitespace().filter(|word| word.chars().any(char::is_alphanumeric)).count() as u32
}

fn count(root: &Element, local: &str) -> u32 {
    root.descendants_any(local).count() as u32
}

fn text_blocks(root: &Element) -> Vec<String> {
    root.descendants(ns::A, "p")
        .map(|paragraph| paragraph.descendants(ns::A, "t").map(Element::text).collect::<String>())
        .filter(|text| !text.trim().is_empty())
        .collect()
}

fn all_text(root: &Element) -> String {
    root.descendants(ns::A, "t").map(Element::text).collect::<Vec<_>>().join(" ")
}

fn fnv(bytes: &[u8]) -> String {
    let mut hash = 0xcbf29ce484222325u64;
    for byte in bytes {
        hash ^= u64::from(*byte);
        hash = hash.wrapping_mul(0x100000001b3);
    }
    format!("{hash:016x}")
}

/// One relationship of a part, as the analysis needs it.
struct Relationship {
    kind: String,
    id: String,
    /// Package path for an internal target, raw URL for an external one.
    target: String,
    external: bool,
}

/// Every relationship of `part`, from one parse of its relationship part.
fn relationships(
    parts: &BTreeMap<String, Vec<u8>>,
    part: &str,
) -> Result<Vec<Relationship>, ConvertError> {
    let Some(rels_bytes) = parts.get(&rels_part_for(part)) else { return Ok(Vec::new()) };
    let root = parse_xml(rels_bytes)?;
    Ok(root
        .descendants_any("Relationship")
        .filter_map(|rel| {
            let kind = rel.attr_any("Type")?;
            let id = rel.attr_any("Id")?;
            let target = rel.attr_any("Target")?;
            let external = rel
                .attr_any("TargetMode")
                .is_some_and(|value| value.eq_ignore_ascii_case("external"));
            let target =
                if external { target.to_string() } else { path::resolve(part, target).ok()?.path };
            Some(Relationship { kind: kind.to_string(), id: id.to_string(), target, external })
        })
        .collect())
}

/// The `(id, target)` pairs of one relationship type, sorted as before.
fn targets_of(rels: &[Relationship], suffix: &str) -> Vec<(String, String)> {
    let mut targets: Vec<(String, String)> = rels
        .iter()
        .filter(|rel| rel.kind.ends_with(suffix))
        .filter(|rel| !rel.external || suffix.ends_with("/hyperlink"))
        .map(|rel| (rel.id.clone(), rel.target.clone()))
        .collect();
    targets.sort();
    targets
}

fn slide_locators(bytes: &[u8]) -> Result<Vec<SourceLocator>, ConvertError> {
    Ok(to_document_with_source(bytes, Format::Pptx)?
        .source
        .nodes
        .into_iter()
        .filter(|node| node.locator.kind == SourceNodeKind::Slide)
        .map(|node| node.locator)
        .collect())
}

fn notes_text(
    parts: &BTreeMap<String, Vec<u8>>,
    rels: &[Relationship],
) -> Result<String, ConvertError> {
    let target = targets_of(rels, "/notesSlide").into_iter().next();
    match target.and_then(|(_, part)| parts.get(&part)) {
        Some(bytes) => Ok(all_text(&parse_xml(bytes)?)),
        None => Ok(String::new()),
    }
}

/// Measure one slide, returning the parsed slide tree alongside the snapshot so
/// no caller has to parse the same slide twice.
fn snapshot(
    parts: &BTreeMap<String, Vec<u8>>,
    locator: SourceLocator,
    slide_number: u32,
) -> Result<(PptxSlideSnapshot, Element), ConvertError> {
    let bytes = parts
        .get(&locator.part)
        .ok_or_else(|| ConvertError::MissingPart { part: locator.part.clone() })?;
    let root = parse_xml(bytes)?;
    let rels = relationships(parts, &locator.part)?;
    let hyperlinks = targets_of(&rels, "/hyperlink");
    let images = targets_of(&rels, "/image");
    let charts = targets_of(&rels, "/chart");
    let image_fingerprints = images
        .iter()
        .filter_map(|(_, part)| parts.get(part).map(|bytes| format!("{part}:{}", fnv(bytes))))
        .collect();
    let chart_fingerprints = charts
        .iter()
        .filter_map(|(_, part)| parts.get(part).map(|bytes| format!("{part}:{}", fnv(bytes))))
        .collect();
    let table_fingerprints = root
        .descendants(ns::A, "tbl")
        .enumerate()
        .map(|(index, table)| format!("{}:{}", index + 1, fnv(format!("{table:?}").as_bytes())))
        .collect();
    let video_count = count(&root, "videoFile") + count(&root, "video");
    let audio_count = count(&root, "audioFile") + count(&root, "audio");
    let notes = notes_text(parts, &rels)?;
    let snapshot = PptxSlideSnapshot {
        slide_number,
        locator,
        text: all_text(&root),
        notes,
        shape_count: count(&root, "sp")
            + count(&root, "pic")
            + count(&root, "graphicFrame")
            + count(&root, "cxnSp"),
        text_box_count: root
            .descendants(ns::P, "sp")
            .filter(|shape| {
                shape.first_descendant(ns::P, "txBody").is_some()
                    && !all_text(shape).trim().is_empty()
            })
            .count() as u32,
        table_count: count(&root, "tbl"),
        chart_count: charts.len() as u32,
        image_count: count(&root, "pic"),
        hyperlink_count: count(&root, "hlinkClick") + count(&root, "hlinkMouseOver"),
        video_count,
        audio_count,
        media_count: video_count + audio_count + count(&root, "media"),
        text_blocks: text_blocks(&root),
        hyperlink_targets: hyperlinks.into_iter().map(|(_, target)| target).collect(),
        image_fingerprints,
        chart_fingerprints,
        table_fingerprints,
    };
    Ok((snapshot, root))
}

/// Snapshot every slide from parts the caller already inflated.
fn snapshots_in(
    bytes: &[u8],
    parts: &BTreeMap<String, Vec<u8>>,
) -> Result<Vec<(PptxSlideSnapshot, Element)>, ConvertError> {
    slide_locators(bytes)?
        .into_iter()
        .enumerate()
        .map(|(index, locator)| snapshot(parts, locator, index as u32 + 1))
        .collect()
}

fn snapshots(bytes: &[u8]) -> Result<Vec<PptxSlideSnapshot>, ConvertError> {
    let parts = archive_parts(bytes)?;
    Ok(snapshots_in(bytes, &parts)?.into_iter().map(|(snapshot, _)| snapshot).collect())
}

/// Compute the production measurements used by Glinda's PowerPoint inspection job.
pub fn pptx_production_metrics(
    bytes: &[u8],
    file_name: &str,
) -> Result<PptxProductionMetrics, ConvertError> {
    let parts = archive_parts(bytes)?;
    let presentation = parse_xml(
        parts
            .get("ppt/presentation.xml")
            .ok_or_else(|| ConvertError::MissingPart { part: "ppt/presentation.xml".into() })?,
    )?;
    let size = presentation.first_descendant(ns::P, "sldSz");
    let width = size
        .and_then(|value| value.attr(ns::P, "cx"))
        .and_then(|value| value.parse().ok())
        .unwrap_or(0);
    let height = size
        .and_then(|value| value.attr(ns::P, "cy"))
        .and_then(|value| value.parse().ok())
        .unwrap_or(0);
    let mut fonts = Vec::new();
    let mut slides = Vec::new();
    for (snap, root) in snapshots_in(bytes, &parts)? {
        fonts.extend(
            root.descendants_any("latin")
                .filter_map(|font| font.attr_any("typeface"))
                .filter(|font| !font.starts_with('+'))
                .map(str::to_string),
        );
        let hidden = root
            .first_descendant(ns::P, "sld")
            .and_then(|slide| slide.attr(ns::P, "show"))
            .is_some_and(|show| show == "0" || show.eq_ignore_ascii_case("false"));
        let small = root
            .descendants(ns::A, "rPr")
            .filter(|run| {
                run.attr(ns::A, "sz")
                    .and_then(|size| size.parse::<u32>().ok())
                    .is_some_and(|size| size < 1200)
            })
            .count() as u32;
        let transitions = count(&root, "transition");
        let animated = root.descendant_elems().any(|element| {
            element.local.starts_with("anim") || element.local == "cmd" || element.local == "set"
        });
        let word_count = count_words(&snap.text);
        let dense = word_count >= 120 || snap.text_box_count >= 10 || small > 0;
        slides.push(PptxSlideProductionMetrics {
            slide_number: snap.slide_number,
            locator: snap.locator,
            hidden,
            word_count,
            notes_word_count: count_words(&snap.notes),
            text_box_count: snap.text_box_count,
            table_count: snap.table_count,
            chart_count: snap.chart_count,
            image_count: snap.image_count,
            hyperlink_count: snap.hyperlink_count,
            video_count: snap.video_count,
            audio_count: snap.audio_count,
            media_count: snap.media_count,
            transition_count: transitions,
            animations_present: animated,
            small_font_run_count: small,
            dense,
        });
    }
    fonts.sort_by_key(|font| font.to_lowercase());
    fonts.dedup_by(|a, b| a.eq_ignore_ascii_case(b));
    let sum = |f: fn(&PptxSlideProductionMetrics) -> u32| slides.iter().map(f).sum();
    let slide_words = sum(|s| s.word_count);
    let notes_words = sum(|s| s.notes_word_count);
    let media = sum(|s| s.media_count);
    let hyperlinks = sum(|s| s.hyperlink_count);
    let animations = slides.iter().any(|s| s.animations_present);
    Ok(PptxProductionMetrics {
        file_name: file_name.into(),
        total_slides: slides.len() as u32,
        hidden_slides: slides.iter().filter(|s| s.hidden).count() as u32,
        slide_word_count: slide_words,
        notes_word_count: notes_words,
        total_word_count: slide_words + notes_words,
        text_box_count: sum(|s| s.text_box_count),
        table_count: sum(|s| s.table_count),
        chart_count: sum(|s| s.chart_count),
        image_count: sum(|s| s.image_count),
        // Both fields state the same list; only one of them can own it.
        non_theme_fonts: fonts.clone(),
        unique_fonts: fonts,
        animations_present: animations,
        hyperlink_count: hyperlinks,
        interactive_present: hyperlinks > 0 || animations || media > 0,
        video_count: sum(|s| s.video_count),
        audio_count: sum(|s| s.audio_count),
        media_count: media,
        transition_count: sum(|s| s.transition_count),
        slide_width_emu: width,
        slide_height_emu: height,
        aspect_ratio: if height == 0 { 0.0 } else { width as f64 / height as f64 },
        small_font_run_count: sum(|s| s.small_font_run_count),
        dense_slide_count: slides.iter().filter(|s| s.dense).count() as u32,
        slides,
    })
}

/// Theme colours, theme fonts, and per-slide background and font facts.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct PptxDesignFacts {
    /// Named colours from `a:clrScheme`.
    pub theme_colors: Vec<PptxThemeColor>,
    /// Latin typefaces from the theme font scheme and slide runs.
    pub fonts: Vec<String>,
    /// One entry per slide in presentation order.
    pub slides: Vec<PptxSlideDesign>,
}

/// One colour in a theme colour scheme.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct PptxThemeColor {
    /// Scheme slot such as `dk1` or `accent1`.
    pub name: String,
    /// `srgbClr` value, `sysClr` lastClr, or scheme name.
    pub value: String,
}

/// Background and fonts for one slide.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct PptxSlideDesign {
    /// 1-based slide number.
    pub slide_number: u32,
    /// Native slide locator.
    pub locator: SourceLocator,
    /// Solid or scheme background colour, if present.
    pub background: Option<String>,
    /// Non-theme latin typefaces used on the slide.
    pub fonts: Vec<String>,
}

/// Inspect theme colours, slide backgrounds and fonts without returning XML.
pub fn pptx_inspect_design(bytes: &[u8]) -> Result<PptxDesignFacts, ConvertError> {
    let parts = archive_parts(bytes)?;
    let theme_xml =
        parts.iter().find(|(name, _)| name.starts_with("ppt/theme/") && name.ends_with(".xml"));
    let mut theme_colors = Vec::new();
    let mut fonts = Vec::new();
    if let Some((_, xml)) = theme_xml {
        let theme = parse_xml(xml)?;
        if let Some(scheme) = theme.first_descendant(ns::A, "clrScheme") {
            for child in scheme.child_elems() {
                if let Some(value) = color_token(child) {
                    theme_colors.push(PptxThemeColor { name: child.local.clone(), value });
                }
            }
        }
        for latin in theme.descendants(ns::A, "latin") {
            if let Some(face) = latin.attr_any("typeface")
                && !face.is_empty()
                && !face.starts_with('+')
            {
                fonts.push(face.to_string());
            }
        }
    }
    let mut slides = Vec::new();
    for (index, locator) in slide_locators(bytes)?.into_iter().enumerate() {
        let xml = parts
            .get(&locator.part)
            .ok_or_else(|| ConvertError::MissingPart { part: locator.part.clone() })?;
        let root = parse_xml(xml)?;
        let background = root
            .first_descendant(ns::P, "bg")
            .and_then(color_token)
            .or_else(|| root.first_descendant(ns::P, "bgPr").and_then(color_token));
        let mut slide_fonts = Vec::new();
        for latin in root.descendants_any("latin") {
            if let Some(face) = latin.attr_any("typeface")
                && !face.starts_with('+')
                && !face.is_empty()
            {
                slide_fonts.push(face.to_string());
                fonts.push(face.to_string());
            }
        }
        slide_fonts.sort_by_key(|font| font.to_lowercase());
        slide_fonts.dedup_by(|a, b| a.eq_ignore_ascii_case(b));
        slides.push(PptxSlideDesign {
            slide_number: index as u32 + 1,
            locator,
            background,
            fonts: slide_fonts,
        });
    }
    fonts.sort_by_key(|font| font.to_lowercase());
    fonts.dedup_by(|a, b| a.eq_ignore_ascii_case(b));
    Ok(PptxDesignFacts { theme_colors, fonts, slides })
}

fn color_token(element: &Element) -> Option<String> {
    element
        .first_descendant(ns::A, "srgbClr")
        .and_then(|color| color.attr_any("val"))
        .or_else(|| {
            element
                .first_descendant(ns::A, "sysClr")
                .and_then(|color| color.attr_any("lastClr").or_else(|| color.attr_any("val")))
        })
        .or_else(|| {
            element.first_descendant(ns::A, "schemeClr").and_then(|color| color.attr_any("val"))
        })
        .map(str::to_string)
}

fn change(
    changes: &mut Vec<PptxSlideChange>,
    kind: &str,
    label: &str,
    original: String,
    revised: String,
) {
    if original != revised {
        changes.push(PptxSlideChange { kind: kind.into(), label: label.into(), original, revised });
    }
}

fn compare_slide(
    number: u32,
    original: Option<PptxSlideSnapshot>,
    revised: Option<PptxSlideSnapshot>,
) -> PptxSlideDiff {
    let mut changes = Vec::new();
    match (&original, &revised) {
        (None, Some(value)) => change(
            &mut changes,
            "slide",
            "Slide added in revised deck",
            String::new(),
            value.text.clone(),
        ),
        (Some(value), None) => change(
            &mut changes,
            "slide",
            "Slide removed from revised deck",
            value.text.clone(),
            String::new(),
        ),
        (Some(a), Some(b)) => {
            change(&mut changes, "text", "Slide text", a.text.clone(), b.text.clone());
            change(&mut changes, "notes", "Speaker notes", a.notes.clone(), b.notes.clone());
            macro_rules! numeric {
                ($field:ident, $kind:literal, $label:literal) => {
                    change(&mut changes, $kind, $label, a.$field.to_string(), b.$field.to_string())
                };
            }
            numeric!(shape_count, "shape-count", "Shape count");
            numeric!(text_box_count, "text-box-count", "Text box count");
            numeric!(table_count, "table-count", "Table count");
            numeric!(chart_count, "chart-count", "Chart count");
            numeric!(image_count, "image-count", "Image count");
            numeric!(media_count, "media-count", "Media count");
            numeric!(video_count, "video-count", "Video count");
            numeric!(audio_count, "audio-count", "Audio count");
            numeric!(hyperlink_count, "hyperlink-count", "Hyperlink count");
            change(
                &mut changes,
                "hyperlink-targets",
                "Hyperlink targets",
                a.hyperlink_targets.join("\n"),
                b.hyperlink_targets.join("\n"),
            );
            change(
                &mut changes,
                "text-blocks",
                "Text blocks",
                a.text_blocks.join("\n"),
                b.text_blocks.join("\n"),
            );
            change(
                &mut changes,
                "image-content",
                "Embedded image content",
                a.image_fingerprints.join("\n"),
                b.image_fingerprints.join("\n"),
            );
            change(
                &mut changes,
                "chart-content",
                "Chart content",
                a.chart_fingerprints.join("\n"),
                b.chart_fingerprints.join("\n"),
            );
            change(
                &mut changes,
                "table-content",
                "Table content",
                a.table_fingerprints.join("\n"),
                b.table_fingerprints.join("\n"),
            );
        }
        (None, None) => unreachable!(),
    }
    let status = match (&original, &revised, changes.is_empty()) {
        (None, Some(_), _) => PptxSlideStatus::Added,
        (Some(_), None, _) => PptxSlideStatus::Removed,
        (Some(_), Some(_), true) => PptxSlideStatus::Unchanged,
        _ => PptxSlideStatus::Changed,
    };
    PptxSlideDiff { slide_number: number, status, changes, original, revised }
}

/// Compare 2 decks in presentation order and retain each slide's native locator.
pub fn pptx_compare(
    original: &[u8],
    revised: &[u8],
    original_name: &str,
    revised_name: &str,
) -> Result<PptxComparison, ConvertError> {
    let original_slides = snapshots(original)?;
    let revised_slides = snapshots(revised)?;
    let count = original_slides.len().max(revised_slides.len());
    let slides = (0..count)
        .map(|index| {
            compare_slide(
                index as u32 + 1,
                original_slides.get(index).cloned(),
                revised_slides.get(index).cloned(),
            )
        })
        .collect::<Vec<_>>();
    Ok(PptxComparison {
        original_file_name: original_name.into(),
        revised_file_name: revised_name.into(),
        original_slide_count: original_slides.len() as u32,
        revised_slide_count: revised_slides.len() as u32,
        compared_slide_count: original_slides.len().min(revised_slides.len()) as u32,
        added_slides: slides.iter().filter(|s| s.status == PptxSlideStatus::Added).count() as u32,
        removed_slides: slides.iter().filter(|s| s.status == PptxSlideStatus::Removed).count()
            as u32,
        changed_slides: slides.iter().filter(|s| s.status == PptxSlideStatus::Changed).count()
            as u32,
        change_count: slides.iter().map(|s| s.changes.len() as u32).sum(),
        slides,
    })
}

#[cfg(test)]
mod tests {
    use super::*;
    use std::io::{Cursor, Write};

    fn zip_parts(parts: &[(&str, &[u8])]) -> Vec<u8> {
        let mut writer = zip::ZipWriter::new(Cursor::new(Vec::new()));
        for (name, bytes) in parts {
            writer.start_file(*name, zip::write::SimpleFileOptions::default()).unwrap();
            writer.write_all(bytes).unwrap();
        }
        writer.finish().unwrap().into_inner()
    }

    fn design_deck() -> Vec<u8> {
        zip_parts(&[
            ("[Content_Types].xml", br#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/></Types>"#),
            ("ppt/presentation.xml", br#"<p:presentation xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><p:sldIdLst><p:sldId id="256" r:id="rId1"/></p:sldIdLst></p:presentation>"#),
            ("ppt/_rels/presentation.xml.rels", br#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="theme/theme1.xml"/></Relationships>"#),
            ("ppt/slides/slide1.xml", br#"<p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><p:cSld><p:bg><p:bgPr><a:solidFill><a:srgbClr val="112233"/></a:solidFill></p:bgPr></p:bg><p:spTree><p:sp><p:txBody><a:p><a:r><a:rPr><a:latin typeface="Arial"/></a:rPr><a:t>Hi</a:t></a:r></a:p></p:txBody></p:sp></p:spTree></p:cSld></p:sld>"#),
            ("ppt/theme/theme1.xml", br#"<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:themeElements><a:clrScheme name="Office"><a:dk1><a:sysClr val="windowText" lastClr="000000"/></a:dk1><a:lt1><a:srgbClr val="FFFFFF"/></a:lt1></a:clrScheme><a:fontScheme name="Office"><a:majorFont><a:latin typeface="Calibri"/></a:majorFont><a:minorFont><a:latin typeface="Calibri Light"/></a:minorFont></a:fontScheme></a:themeElements></a:theme>"#),
            ("custom/keep.bin", b"keep-exact"),
        ])
    }

    #[test]
    fn inspect_design_reads_theme_colors_background_and_fonts() {
        let bytes = design_deck();
        let facts = pptx_inspect_design(&bytes).unwrap();
        assert!(
            facts.theme_colors.iter().any(|color| color.name == "dk1" && color.value == "000000")
        );
        assert!(
            facts.theme_colors.iter().any(|color| color.name == "lt1" && color.value == "FFFFFF")
        );
        assert!(facts.fonts.iter().any(|font| font == "Calibri"));
        assert!(facts.fonts.iter().any(|font| font == "Arial"));
        assert_eq!(facts.slides.len(), 1);
        assert_eq!(facts.slides[0].background.as_deref(), Some("112233"));
        assert!(facts.slides[0].fonts.iter().any(|font| font == "Arial"));
        to_document_with_source(&bytes, Format::Pptx).unwrap();
        assert_eq!(archive_parts(&bytes).unwrap()["custom/keep.bin"], b"keep-exact");
    }

    #[test]
    fn inspect_design_rejects_malformed_bytes() {
        assert!(pptx_inspect_design(b"not-a-pptx").is_err());
    }
}
