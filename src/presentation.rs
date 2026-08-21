//! Conservative PPTX preservation and native-locator edits.

use crate::error::ConvertError;
use crate::formats::docx::edit::parse_canonical_runs;
use crate::model::{SourceLocator, SourceNodeKind};
use crate::spreadsheet::{PreservationEntry, PreservationLedger};
use crate::{Format, to_document_with_source};
use quick_xml::events::{BytesStart, BytesText, Event};
use quick_xml::{Reader, Writer};
use std::collections::BTreeMap;
use std::io::{Cursor, Read, Write};

const SLIDE_REL: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide";
const NOTES_REL: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesSlide";

/// One directly addressable string stored in a PowerPoint chart part.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct PptxChartText {
    /// Reader-produced address of the native `a:t` or cached `c:v` element.
    pub locator: SourceLocator,
    /// Native chart role.
    pub kind: PptxChartTextKind,
    /// Native string value.
    pub value: String,
}

/// Chart text roles used by Glinda's translation caller.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum PptxChartTextKind {
    /// Rich text, including chart and axis titles.
    RichText,
    /// A string-cache point, including series and category labels.
    StringCache,
}

/// Read every directly stored chart string with a stable native address.
pub fn pptx_chart_text(bytes: &[u8]) -> Result<Vec<PptxChartText>, ConvertError> {
    let parts = archive_read(bytes, |name, _| is_chart_part(name))?.parts;
    let mut output = Vec::new();
    for (part, bytes) in parts.iter() {
        let xml = std::str::from_utf8(bytes)
            .map_err(|_| ConvertError::malformed_part(part, "chart XML is not UTF-8"))?;
        let mut index = 0u32;
        for (kind, tag) in
            [(PptxChartTextKind::RichText, "a:t"), (PptxChartTextKind::StringCache, "c:v")]
        {
            for (_, _, value) in text_element_ranges(xml, tag) {
                if !value.trim().is_empty() {
                    output.push(PptxChartText {
                        locator: SourceLocator {
                            format: "pptx".into(),
                            part: part.clone(),
                            kind: SourceNodeKind::Unknown,
                            native_id: Some(format!("chart-text-{index}")),
                            native_name: Some(tag.into()),
                            path: vec![index],
                        },
                        kind,
                        value: xml_unescape(value),
                    });
                    index += 1;
                }
            }
        }
    }
    Ok(output)
}

fn is_chart_part(name: &str) -> bool {
    name.starts_with("ppt/charts/chart") && name.ends_with(".xml")
}

/// Replace one reader-addressed chart string without rewriting unrelated parts.
pub fn pptx_replace_chart_text(
    bytes: &[u8],
    locator: &SourceLocator,
    value: &str,
) -> Result<(Vec<u8>, PreservationLedger), ConvertError> {
    require_locator(locator, &[SourceNodeKind::Unknown])?;
    let expected = locator
        .native_id
        .as_deref()
        .and_then(|v| v.strip_prefix("chart-text-"))
        .and_then(|v| v.parse::<usize>().ok())
        .ok_or_else(|| {
            ConvertError::Unsupported("operation requires a chart-text locator".into())
        })?;
    edit_locator_part(bytes, locator, "addressed chart cache edit", |xml| {
        let mut ranges = Vec::new();
        for tag in ["a:t", "c:v"] {
            ranges.extend(
                text_element_ranges(xml, tag).into_iter().filter(|(_, _, v)| !v.trim().is_empty()),
            );
        }
        let (start, end, _) = ranges.get(expected).copied().ok_or_else(|| {
            ConvertError::Unsupported("chart text locator no longer resolves".into())
        })?;
        Ok(replace_range(xml, start, end, &xml_escape(value)))
    })
}

/// One series in a chart-data fill.
#[derive(Debug, Clone, PartialEq)]
pub struct PptxChartSeriesFill {
    /// Series name written into the existing series slot.
    pub name: String,
    /// Values, one per category.
    pub values: Vec<f64>,
}

const FILLABLE_CHART_TYPES: &[&str] = &[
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
];

/// DrawingML chart type of a chart part, when it is one Glinda can fill.
pub fn chart_type_of(xml: &str) -> Option<&'static str> {
    FILLABLE_CHART_TYPES.iter().copied().find(|name| xml.contains(&format!("<c:{name}")))
}

/// How many `<c:ser>` blocks the chart already has.
pub fn chart_series_count(xml: &str) -> u32 {
    xml.matches("<c:ser>").count() as u32
}

/// How many category cache points the first series already has.
pub fn chart_category_count(xml: &str) -> u32 {
    first_series(xml)
        .and_then(|ser| first_tagged_block(ser, "c:cat"))
        .and_then(|cat| first_cache(cat))
        .map(cache_point_count)
        .unwrap_or(0)
}

/// Replace categories and series values of an existing chart.
///
/// Keeps chart type, style, series formatting and package relationships. Updates
/// the chart cache and, when present, the matching embedded workbook cells.
pub fn pptx_fill_chart(
    bytes: &[u8],
    locator: &SourceLocator,
    categories: &[String],
    series: &[PptxChartSeriesFill],
) -> Result<(Vec<u8>, PreservationLedger), ConvertError> {
    if locator.format != "pptx"
        || locator.kind != SourceNodeKind::Chart
        || !locator.part.starts_with("ppt/charts/")
    {
        return Err(ConvertError::Unsupported(
            "chart fill requires a reader-produced PPTX chart locator".into(),
        ));
    }
    if categories.is_empty() || series.is_empty() {
        return Err(ConvertError::Unsupported("chart fill needs categories and series".into()));
    }
    if series.iter().any(|one| one.values.len() != categories.len()) {
        return Err(ConvertError::Unsupported(
            "each series must have one value for every category".into(),
        ));
    }
    let chart_rels = rels_part_for(&locator.part);
    let original = archive_read(bytes, |name, _| {
        name == locator.part || name == chart_rels || name.starts_with("ppt/embeddings/")
    })?
    .parts;
    let xml = text_part(&original, &locator.part)?;
    let chart_type = chart_type_of(xml)
        .ok_or_else(|| ConvertError::Unsupported("that chart type cannot be filled".into()))?;
    let series_count = chart_series_count(xml);
    let category_count = chart_category_count(xml);
    if series.len() as u32 > series_count {
        return Err(ConvertError::Unsupported(format!(
            "that chart has {series_count} series; {} series does not fit",
            series.len()
        )));
    }
    if categories.len() as u32 > category_count {
        return Err(ConvertError::Unsupported(format!(
            "that chart has {category_count} categories; {} categories does not fit",
            categories.len()
        )));
    }
    let style = chart_style(xml);
    let filled = fill_chart_xml(xml, categories, series)?;
    if chart_type_of(&filled) != Some(chart_type) {
        return Err(ConvertError::malformed("filling the chart changed its type"));
    }
    if chart_style(&filled) != style {
        return Err(ConvertError::malformed("filling the chart changed its style"));
    }
    let mut changes = BTreeMap::from([(locator.part.clone(), filled.into_bytes())]);
    if let Some(embedding) = chart_embedding_part(&locator.part, &original) {
        if !embedding.ends_with(".xlsx") {
            return Err(ConvertError::Unsupported(format!(
                "the embedded chart workbook {embedding} is not an xlsx package"
            )));
        }
        let workbook = original
            .get(&embedding)
            .ok_or_else(|| ConvertError::MissingPart { part: embedding.clone() })?;
        changes.insert(embedding, fill_embedded_chart_workbook(workbook, categories, series)?);
    }
    finish_changes(bytes, changes, "addressed chart data fill")
}

fn chart_style(xml: &str) -> Option<String> {
    let start = xml.find("<c:style")?;
    let rest = &xml[start..];
    let val = rest.find("val=\"").map(|at| at + 5)?;
    let end = rest[val..].find('"')?;
    Some(rest[val..val + end].to_string())
}

fn first_series(xml: &str) -> Option<&str> {
    let start = xml.find("<c:ser>")?;
    let end = xml[start..].find("</c:ser>")? + start + "</c:ser>".len();
    Some(&xml[start..end])
}

fn first_tagged_block<'a>(xml: &'a str, tag: &str) -> Option<&'a str> {
    let open = format!("<{tag}");
    let close = format!("</{tag}>");
    let start = xml.find(&open)?;
    let end = xml[start..].find(&close)? + start + close.len();
    Some(&xml[start..end])
}

fn first_cache(xml: &str) -> Option<&str> {
    ["c:strCache", "c:strLit", "c:numCache", "c:numLit"]
        .into_iter()
        .find_map(|tag| first_tagged_block(xml, tag))
}

fn cache_point_count(cache: &str) -> u32 {
    if let Some(at) = cache.find("<c:ptCount") {
        let rest = &cache[at..];
        if let Some(val) = rest.find("val=\"") {
            let start = val + 5;
            if let Some(end) = rest[start..].find('"') {
                if let Ok(count) = rest[start..start + end].parse::<u32>() {
                    return count;
                }
            }
        }
    }
    cache.matches("<c:pt ").count() as u32
}

fn fill_chart_xml(
    xml: &str,
    categories: &[String],
    series: &[PptxChartSeriesFill],
) -> Result<String, ConvertError> {
    let last_row = 1 + categories.len();
    let mut output = String::new();
    let mut cursor = 0;
    let mut series_index = 0usize;
    while let Some(relative) = xml[cursor..].find("<c:ser>") {
        let start = cursor + relative;
        output.push_str(&xml[cursor..start]);
        let end = xml[start..]
            .find("</c:ser>")
            .map(|at| start + at + "</c:ser>".len())
            .ok_or_else(|| ConvertError::malformed("chart series is not closed"))?;
        let mut ser = xml[start..end].to_string();
        if let Some(next) = series.get(series_index) {
            ser = replace_named_cache(&ser, "c:tx", &[xml_escape(&next.name)])?;
            ser = replace_named_cache(
                &ser,
                "c:cat",
                &categories.iter().map(|v| xml_escape(v)).collect::<Vec<_>>(),
            )?;
            ser = replace_named_cache(
                &ser,
                "c:val",
                &next.values.iter().map(|v| v.to_string()).collect::<Vec<_>>(),
            )?;
            ser = rewrite_series_formulas(&ser, last_row, series_index);
        }
        output.push_str(&ser);
        cursor = end;
        series_index += 1;
    }
    output.push_str(&xml[cursor..]);
    Ok(output)
}

fn replace_named_cache(xml: &str, owner: &str, values: &[String]) -> Result<String, ConvertError> {
    let Some(owner_xml) = first_tagged_block(xml, owner) else {
        return Ok(xml.to_string());
    };
    let Some(cache) = first_cache(owner_xml) else {
        return Ok(xml.to_string());
    };
    let cache_start = xml
        .find(cache)
        .ok_or_else(|| ConvertError::malformed("chart cache could not be located"))?;
    let rebuilt = rebuild_cache(cache, values);
    Ok(replace_range(xml, cache_start, cache_start + cache.len(), &rebuilt))
}

fn rebuild_cache(cache: &str, values: &[String]) -> String {
    let tag = if cache.starts_with("<c:num") { "c:numCache" } else { "c:strCache" };
    let format = first_tagged_block(cache, "c:formatCode").unwrap_or("");
    let mut out = format!("<{tag}>");
    out.push_str(format);
    out.push_str(&format!("<c:ptCount val=\"{}\"/>", values.len()));
    for (idx, value) in values.iter().enumerate() {
        out.push_str(&format!("<c:pt idx=\"{idx}\"><c:v>{value}</c:v></c:pt>"));
    }
    out.push_str(&format!("</{tag}>"));
    out
}

fn rewrite_series_formulas(xml: &str, last_row: usize, series_index: usize) -> String {
    let column = column_letters(series_index + 1);
    let mut output = xml.to_string();
    if let Some(cat) = first_tagged_block(&output, "c:cat") {
        if let Some(updated) = rewrite_formula_in(cat, last_row, "A") {
            output = output.replacen(cat, &updated, 1);
        }
    }
    if let Some(val) = first_tagged_block(&output, "c:val") {
        if let Some(updated) = rewrite_formula_in(val, last_row, &column) {
            output = output.replacen(val, &updated, 1);
        }
    }
    output
}

fn rewrite_formula_in(xml: &str, last_row: usize, column: &str) -> Option<String> {
    let start = xml.find("<c:f>")?;
    let end = xml[start..].find("</c:f>")? + start;
    let formula = &xml[start + 5..end];
    let Some((sheet, _)) = formula.split_once('!') else {
        return None;
    };
    let start_row = formula
        .rsplit('$')
        .next()
        .and_then(|v| {
            v.chars().take_while(|ch| ch.is_ascii_digit()).collect::<String>().parse::<usize>().ok()
        })
        .unwrap_or(2);
    let rewritten = format!("{sheet}!${column}${start_row}:${column}${last_row}");
    Some(replace_range(xml, start + 5, end, &rewritten))
}

fn column_letters(mut index: usize) -> String {
    let mut letters = String::new();
    loop {
        letters.insert(0, (b'A' + (index % 26) as u8) as char);
        if index < 26 {
            break;
        }
        index = index / 26 - 1;
    }
    letters
}

fn chart_embedding_part(chart_part: &str, parts: &BTreeMap<String, Vec<u8>>) -> Option<String> {
    let name = chart_part.rsplit('/').next()?;
    let rels_part = format!("ppt/charts/_rels/{name}.rels");
    let rels = std::str::from_utf8(parts.get(&rels_part)?).ok()?;
    let target_at = rels.find("Target=\"")?;
    let rest = &rels[target_at + 8..];
    let end = rest.find('"')?;
    let target = rest[..end].replace("../", "ppt/");
    if target.contains("embeddings/") { Some(target) } else { None }
}

fn fill_embedded_chart_workbook(
    workbook: &[u8],
    categories: &[String],
    series: &[PptxChartSeriesFill],
) -> Result<Vec<u8>, ConvertError> {
    let parsed = crate::formats::parse_with_source(workbook, crate::Format::Excel)?;
    let sheet = parsed
        .source
        .nodes
        .iter()
        .find(|node| node.locator.kind == SourceNodeKind::Sheet)
        .ok_or_else(|| ConvertError::malformed("embedded chart workbook has no sheet"))?;
    let mut current = workbook.to_vec();
    for (index, one) in series.iter().enumerate() {
        let address = format!("{}1", column_letters(index + 1));
        current = crate::spreadsheet::xlsx_edit_cell_at(
            &current,
            &sheet.locator,
            &address,
            crate::spreadsheet::XlsxCellEdit::SetValue(crate::spreadsheet::XlsxValue::String(
                one.name.clone(),
            )),
        )?
        .0;
    }
    for (row, category) in categories.iter().enumerate() {
        let address = format!("A{}", row + 2);
        current = crate::spreadsheet::xlsx_edit_cell_at(
            &current,
            &sheet.locator,
            &address,
            crate::spreadsheet::XlsxCellEdit::SetValue(crate::spreadsheet::XlsxValue::String(
                category.clone(),
            )),
        )?
        .0;
        for (col, one) in series.iter().enumerate() {
            let address = format!("{}{}", column_letters(col + 1), row + 2);
            current = crate::spreadsheet::xlsx_edit_cell_at(
                &current,
                &sheet.locator,
                &address,
                crate::spreadsheet::XlsxCellEdit::SetValue(crate::spreadsheet::XlsxValue::Number(
                    one.values[row],
                )),
            )?
            .0;
        }
    }
    Ok(current)
}

fn text_element_ranges<'a>(xml: &'a str, tag: &str) -> Vec<(usize, usize, &'a str)> {
    let mut out = Vec::new();
    let mut cursor = 0;
    let opening = format!("<{tag}");
    let closing = format!("</{tag}>");
    while let Some(at) = xml[cursor..].find(&opening) {
        let tag_start = cursor + at;
        let Some(open_end) = xml[tag_start..].find('>').map(|v| tag_start + v + 1) else { break };
        let Some(close_at) = xml[open_end..].find(&closing).map(|v| open_end + v) else { break };
        out.push((open_end, close_at, &xml[open_end..close_at]));
        cursor = close_at + closing.len();
    }
    out
}

fn xml_unescape(value: &str) -> String {
    value
        .replace("&lt;", "<")
        .replace("&gt;", ">")
        .replace("&quot;", "\"")
        .replace("&apos;", "'")
        .replace("&amp;", "&")
}

fn xml_escape(value: &str) -> String {
    value
        .replace('&', "&amp;")
        .replace('<', "&lt;")
        .replace('>', "&gt;")
        .replace('"', "&quot;")
        .replace('\'', "&apos;")
}

/// Validate a PPTX and return its exact original bytes with a per-part ledger.
pub fn pptx_noop(bytes: &[u8]) -> Result<(Vec<u8>, PreservationLedger), ConvertError> {
    to_document_with_source(bytes, Format::Pptx)?;
    let entries = archive_read(bytes, |_, _| false)?
        .entries
        .into_iter()
        .map(|(part, _)| PreservationEntry { part, byte_identical: true, reason: String::new() })
        .collect();
    Ok((bytes.to_vec(), PreservationLedger { entries }))
}

/// Replace one PPTX paragraph using canonical `[gN]...[/gN]` run markers.
///
/// The paragraph locator must come from `to_document_with_source`. Multiple
/// native runs retain their own formatting because each output marker selects
/// the original run whose complete XML wrapper is reused.
pub fn pptx_replace_paragraph_text(
    bytes: &[u8],
    locator: &SourceLocator,
    marked_text: &str,
) -> Result<(Vec<u8>, PreservationLedger), ConvertError> {
    if locator.format != "pptx" || locator.kind != SourceNodeKind::Paragraph {
        return Err(ConvertError::Unsupported(
            "paragraph replacement requires a reader-produced PPTX paragraph locator".into(),
        ));
    }
    let parsed = to_document_with_source(bytes, Format::Pptx)?;
    let mut runs: Vec<_> = parsed
        .source
        .nodes
        .iter()
        .filter(|node| {
            node.locator.kind == SourceNodeKind::Run
                && node.locator.part == locator.part
                && node.locator.path.starts_with(&locator.path)
        })
        .collect();
    runs.sort_by_key(|node| node.locator.path.last().copied().unwrap_or(0));
    let pieces = parse_canonical_runs(marked_text, runs.len())?;
    let original = archive_selected_parts(bytes, &[locator.part.as_str()])?;
    let slide = original
        .get(&locator.part)
        .ok_or_else(|| ConvertError::MissingPart { part: locator.part.clone() })?;
    let changed = rewrite_paragraph(slide, locator, &pieces)?;
    finish_changes(
        bytes,
        BTreeMap::from([(locator.part.clone(), changed)]),
        "addressed paragraph edit",
    )
}

/// Replace all text in one shape text body. Each input string becomes one paragraph.
pub fn pptx_replace_text(
    bytes: &[u8],
    locator: &SourceLocator,
    lines: &[String],
) -> Result<(Vec<u8>, PreservationLedger), ConvertError> {
    require_locator(locator, &[SourceNodeKind::TextBody])?;
    edit_locator_part(bytes, locator, "addressed text-body edit", |xml| {
        let (start, end) = shape_range(xml, locator)?;
        let shape = &xml[start..end];
        let (body_start, body_end) = text_body_range(shape, locator)?;
        let body = &shape[body_start..body_end];
        let closing = if body.starts_with("<a:txBody") { "</a:txBody>" } else { "</p:txBody>" };
        let paragraphs = xml_elements(body, "a:p")?;
        let head_end = body
            .find("<a:p")
            .or_else(|| body.rfind(closing))
            .ok_or_else(|| ConvertError::malformed("PPTX text body did not resolve"))?;
        let close = body
            .rfind(closing)
            .ok_or_else(|| ConvertError::malformed("PPTX text body is not closed"))?;
        let mut rebuilt = String::from(&body[..head_end]);
        for (index, line) in lines.iter().enumerate() {
            let template = paragraphs.get(index).or_else(|| paragraphs.last()).copied();
            let p_pr = template.and_then(|p| optional_xml_child(p, "a:pPr"));
            let r_pr = template.and_then(|p| optional_xml_child(p, "a:rPr"));
            rebuilt.push_str("<a:p>");
            if let Some(properties) = p_pr {
                rebuilt.push_str(properties);
            }
            rebuilt.push_str("<a:r>");
            if let Some(properties) = r_pr {
                rebuilt.push_str(properties);
            }
            rebuilt.push_str("<a:t>");
            rebuilt.push_str(&escape_xml(line));
            rebuilt.push_str("</a:t></a:r></a:p>");
        }
        if lines.is_empty() {
            rebuilt.push_str("<a:p/>");
        }
        rebuilt.push_str(&body[close..]);
        Ok(replace_range(xml, start + body_start, start + body_end, &rebuilt))
    })
}

/// Set one paragraph's DrawingML list level without changing sibling paragraphs.
pub fn pptx_set_paragraph_level(
    bytes: &[u8],
    locator: &SourceLocator,
    level: u32,
) -> Result<(Vec<u8>, PreservationLedger), ConvertError> {
    require_locator(locator, &[SourceNodeKind::Paragraph])?;
    edit_locator_part(bytes, locator, "addressed paragraph-level edit", |xml| {
        let paragraph = nth_paragraph_range(xml, locator)?;
        let source = &xml[paragraph.0..paragraph.1];
        let changed = if let Some((start, end)) = child_tag_range(source, "a:pPr") {
            replace_range(
                source,
                start,
                end,
                &set_attribute(
                    &source[start..end],
                    "lvl",
                    (level > 0).then(|| level.to_string()).as_deref(),
                ),
            )
        } else if level == 0 {
            source.to_string()
        } else {
            let insert = source
                .find('>')
                .ok_or_else(|| ConvertError::malformed("PPTX paragraph start is malformed"))?
                + 1;
            replace_range(source, insert, insert, &format!("<a:pPr lvl=\"{level}\"/>"))
        };
        Ok(replace_range(xml, paragraph.0, paragraph.1, &changed))
    })
}

/// Replace only the media bytes behind a reader-produced embedded-image relationship.
pub fn pptx_replace_image(
    bytes: &[u8],
    locator: &SourceLocator,
    replacement: &[u8],
) -> Result<(Vec<u8>, PreservationLedger), ConvertError> {
    require_locator(locator, &[SourceNodeKind::Image])?;
    let parsed = to_document_with_source(bytes, Format::Pptx)?;
    let node = parsed.source.nodes.iter().find(|n| &n.locator == locator).ok_or_else(|| {
        ConvertError::Unsupported("image locator is not present in this PPTX".into())
    })?;
    let (rid, embedded) = match &node.metadata {
        Some(crate::model::SourceMetadata::PptxImage { relationship_id, embedded, .. }) => {
            (relationship_id, *embedded)
        }
        _ => {
            return Err(ConvertError::Unsupported(
                "PPTX image has no relationship evidence".into(),
            ));
        }
    };
    if !embedded {
        return Err(ConvertError::Unsupported(
            "linked PPTX images cannot be replaced losslessly".into(),
        ));
    }
    let rels_part = rels_part_for(&locator.part);
    let parts = archive_selected_parts(bytes, &[rels_part.as_str()])?;
    let rels = text_part(&parts, &rels_part)?;
    let target = relationship_target(rels, rid, None)?;
    let media = resolve_part(&locator.part, &target)?;
    finish_changes(
        bytes,
        BTreeMap::from([(media, replacement.to_vec())]),
        "addressed media replacement",
    )
}

/// Replace the text in an existing speaker-notes body.
pub fn pptx_set_notes(
    bytes: &[u8],
    locator: &SourceLocator,
    lines: &[String],
) -> Result<(Vec<u8>, PreservationLedger), ConvertError> {
    require_locator(locator, &[SourceNodeKind::Notes])?;
    edit_locator_part(bytes, locator, "addressed notes edit", |xml| {
        let marker = "type=\"body\"";
        let at = xml.find(marker).ok_or_else(|| {
            ConvertError::Unsupported("notes part has no body placeholder".into())
        })?;
        let body_start = xml[at..]
            .find("<p:txBody")
            .map(|v| at + v)
            .ok_or_else(|| ConvertError::Unsupported("notes body has no text body".into()))?;
        let body_end = xml[body_start..]
            .find("</p:txBody>")
            .map(|v| body_start + v + 11)
            .ok_or_else(|| ConvertError::malformed("notes text body is not closed"))?;
        let body = &xml[body_start..body_end];
        let head_end = body
            .find("<a:p")
            .or_else(|| body.rfind("</p:txBody>"))
            .ok_or_else(|| ConvertError::malformed("notes text body did not resolve"))?;
        let close = body.rfind("</p:txBody>").unwrap();
        let first_paragraph = optional_element(body, "<a:p", "</a:p>");
        let paragraph_properties = first_paragraph.and_then(|p| optional_xml_child(p, "a:pPr"));
        let run_properties = first_paragraph.and_then(|p| optional_xml_child(p, "a:rPr"));
        let mut rebuilt = body[..head_end].to_string();
        for line in lines {
            rebuilt.push_str("<a:p>");
            if let Some(properties) = paragraph_properties {
                rebuilt.push_str(properties);
            }
            rebuilt.push_str("<a:r>");
            if let Some(properties) = run_properties {
                rebuilt.push_str(properties);
            }
            rebuilt.push_str("<a:t>");
            rebuilt.push_str(&escape_xml(line));
            rebuilt.push_str("</a:t></a:r></a:p>");
        }
        if lines.is_empty() {
            rebuilt.push_str("<a:p/>");
        }
        rebuilt.push_str(&body[close..]);
        Ok(replace_range(xml, body_start, body_end, &rebuilt))
    })
}

/// Hide or unhide one slide using `p:sld/@show`.
pub fn pptx_set_slide_hidden(
    bytes: &[u8],
    locator: &SourceLocator,
    hidden: bool,
) -> Result<(Vec<u8>, PreservationLedger), ConvertError> {
    require_locator(locator, &[SourceNodeKind::Slide])?;
    edit_locator_part(bytes, locator, "addressed slide visibility edit", |xml| {
        let (start, end) = start_tag_range(xml, "<p:sld")?;
        let tag = set_attribute(&xml[start..end], "show", hidden.then_some("0"));
        Ok(replace_range(xml, start, end, &tag))
    })
}

/// Hide or unhide one shape using its stable `p:cNvPr/@id`.
pub fn pptx_set_shape_hidden(
    bytes: &[u8],
    locator: &SourceLocator,
    hidden: bool,
) -> Result<(Vec<u8>, PreservationLedger), ConvertError> {
    require_locator(locator, &[SourceNodeKind::Shape, SourceNodeKind::TextBody])?;
    edit_locator_part(bytes, locator, "addressed shape visibility edit", |xml| {
        let (shape_start, shape_end) = shape_range(xml, locator)?;
        let shape = &xml[shape_start..shape_end];
        let (start, end) = start_tag_range(shape, "<p:cNvPr")?;
        let tag = set_attribute(&shape[start..end], "hidden", hidden.then_some("1"));
        Ok(replace_range(xml, shape_start + start, shape_start + end, &tag))
    })
}

/// Set Latin and East Asian fonts on existing run/default-run property nodes.
pub fn pptx_set_fonts(
    bytes: &[u8],
    locator: &SourceLocator,
    latin: Option<&str>,
    east_asian: Option<&str>,
) -> Result<(Vec<u8>, PreservationLedger), ConvertError> {
    require_locator(locator, &[SourceNodeKind::TextBody])?;
    if latin.is_none() && east_asian.is_none() {
        return Err(ConvertError::Unsupported("at least one PPTX font face is required".into()));
    }
    edit_shape_text_body(bytes, locator, "addressed font edit", |body| {
        let mut output = body.to_string();
        for tag in ["a:rPr", "a:defRPr"] {
            output = map_elements(&output, tag, |properties| {
                let mut changed = properties.to_string();
                if let Some(face) = latin {
                    changed = set_font_child(&changed, "a:latin", face);
                }
                if let Some(face) = east_asian {
                    changed = set_font_child(&changed, "a:ea", face);
                }
                changed
            })?;
        }
        Ok(output)
    })
}

/// Replace any existing autofit choice with `a:normAutofit`.
pub fn pptx_set_text_autofit(
    bytes: &[u8],
    locator: &SourceLocator,
) -> Result<(Vec<u8>, PreservationLedger), ConvertError> {
    require_locator(locator, &[SourceNodeKind::TextBody])?;
    edit_shape_text_body(bytes, locator, "addressed autofit edit", |body| {
        let Some((start, end)) = child_tag_range(body, "a:bodyPr") else {
            let insert = body
                .find('>')
                .ok_or_else(|| ConvertError::malformed("PPTX text body is malformed"))?
                + 1;
            return Ok(replace_range(
                body,
                insert,
                insert,
                "<a:bodyPr><a:normAutofit/></a:bodyPr>",
            ));
        };
        let mut body_pr = body[start..end].to_string();
        for tag in ["a:noAutofit", "a:spAutoFit", "a:normAutofit"] {
            body_pr = remove_elements(&body_pr, tag)?;
        }
        if let Some(stripped) = body_pr.strip_suffix("/>") {
            body_pr = format!("{stripped}><a:normAutofit/></a:bodyPr>");
        } else {
            body_pr = insert_before_end(&body_pr, "a:bodyPr", "<a:normAutofit/>")?;
        }
        Ok(replace_range(body, start, end, &body_pr))
    })
}

/// Expand a text shape's width and height by a positive percentage.
pub fn pptx_expand_shape_geometry(
    bytes: &[u8],
    locator: &SourceLocator,
    percent: f64,
) -> Result<(Vec<u8>, PreservationLedger), ConvertError> {
    require_locator(locator, &[SourceNodeKind::TextBody])?;
    if !percent.is_finite() || percent <= 0.0 {
        return Err(ConvertError::Unsupported("PPTX expansion percent must be positive".into()));
    }
    edit_locator_part(bytes, locator, "addressed geometry edit", |xml| {
        let (shape_start, shape_end) = shape_range(xml, locator)?;
        let shape = &xml[shape_start..shape_end];
        let at = shape
            .find("<a:xfrm")
            .ok_or_else(|| ConvertError::Unsupported("PPTX shape has no transform".into()))?;
        let ext_at = shape[at..]
            .find("<a:ext")
            .map(|v| at + v)
            .ok_or_else(|| ConvertError::Unsupported("PPTX shape has no extent".into()))?;
        let end = shape[ext_at..]
            .find('>')
            .map(|v| ext_at + v + 1)
            .ok_or_else(|| ConvertError::malformed("PPTX extent is malformed"))?;
        let mut tag = shape[ext_at..end].to_string();
        for attribute in ["cx", "cy"] {
            if let Some(raw) = attribute_value(&tag, attribute) {
                let value: f64 = raw
                    .parse()
                    .map_err(|_| ConvertError::malformed("PPTX extent is not numeric"))?;
                tag = set_attribute(
                    &tag,
                    attribute,
                    Some(&((value * (1.0 + percent / 100.0)).round() as u64).to_string()),
                );
            }
        }
        Ok(replace_range(xml, shape_start + ext_at, shape_start + end, &tag))
    })
}

/// Set the exact position and size of one reader-addressed shape in EMUs.
pub fn pptx_set_shape_geometry(
    bytes: &[u8],
    locator: &SourceLocator,
    x: i64,
    y: i64,
    width: u64,
    height: u64,
) -> Result<(Vec<u8>, PreservationLedger), ConvertError> {
    require_locator(locator, &[SourceNodeKind::Shape, SourceNodeKind::TextBody])?;
    if width == 0 || height == 0 {
        return Err(ConvertError::Unsupported("PPTX shape size must be positive".into()));
    }
    edit_locator_part(bytes, locator, "addressed exact geometry edit", |xml| {
        let (shape_start, shape_end) = shape_range(xml, locator)?;
        let shape = &xml[shape_start..shape_end];
        let xfrm = shape
            .find("<a:xfrm")
            .ok_or_else(|| ConvertError::Unsupported("PPTX shape has no transform".into()))?;
        let mut changed = shape.to_string();
        for (tag, values) in [
            ("a:off", [("x", x.to_string()), ("y", y.to_string())]),
            ("a:ext", [("cx", width.to_string()), ("cy", height.to_string())]),
        ] {
            let at = changed[xfrm..]
                .find(&format!("<{tag}"))
                .map(|value| xfrm + value)
                .ok_or_else(|| ConvertError::Unsupported(format!("PPTX shape has no {tag}")))?;
            let end = changed[at..]
                .find('>')
                .map(|value| at + value + 1)
                .ok_or_else(|| ConvertError::malformed("PPTX transform is malformed"))?;
            let mut start = changed[at..end].to_string();
            for (name, value) in values {
                start = set_attribute(&start, name, Some(&value));
            }
            changed = replace_range(&changed, at, end, &start);
        }
        Ok(replace_range(xml, shape_start, shape_end, &changed))
    })
}

/// Delete one reader-addressed shape. Relationships and media remain preserved
/// because they may still be shared by another object.
pub fn pptx_delete_shape(
    bytes: &[u8],
    locator: &SourceLocator,
) -> Result<(Vec<u8>, PreservationLedger), ConvertError> {
    require_locator(locator, &[SourceNodeKind::Shape, SourceNodeKind::TextBody])?;
    edit_locator_part(bytes, locator, "addressed shape deletion", |xml| {
        let (start, end) = shape_range(xml, locator)?;
        Ok(replace_range(xml, start, end, ""))
    })
}

/// Normalize non-zero `spc` attributes on run/default-run properties to zero.
pub fn pptx_clear_character_spacing(
    bytes: &[u8],
    locator: &SourceLocator,
) -> Result<(Vec<u8>, PreservationLedger), ConvertError> {
    require_locator(locator, &[SourceNodeKind::TextBody])?;
    edit_shape_text_body(bytes, locator, "addressed character-spacing edit", |body| {
        let mut output = body.to_string();
        for tag in ["a:rPr", "a:defRPr"] {
            output = map_start_tags(&output, tag, |start| {
                if attribute_value(start, "spc").is_some_and(|value| value != "0") {
                    set_attribute(start, "spc", Some("0"))
                } else {
                    start.to_string()
                }
            })?;
        }
        Ok(output)
    })
}

/// Duplicate one slide, retaining its layout/media relationships but removing notes.
pub fn pptx_duplicate_slide(
    bytes: &[u8],
    locator: &SourceLocator,
    new_slide_id: &str,
    new_slide_number: u32,
) -> Result<(Vec<u8>, PreservationLedger), ConvertError> {
    require_locator(locator, &[SourceNodeKind::Slide])?;
    if new_slide_id.is_empty() || new_slide_number == 0 {
        return Err(ConvertError::Unsupported(
            "the duplicate slide needs an id and positive part number".into(),
        ));
    }
    let new_part = format!("ppt/slides/slide{new_slide_number}.xml");
    let source_rels = rels_part_for(&locator.part);
    let new_rels = rels_part_for(&new_part);
    let parts = archive_selected_parts(
        bytes,
        &[
            new_part.as_str(),
            locator.part.as_str(),
            source_rels.as_str(),
            "[Content_Types].xml",
            "ppt/_rels/presentation.xml.rels",
            "ppt/presentation.xml",
        ],
    )?;
    if parts.contains_key(&new_part) {
        return Err(ConvertError::Unsupported(format!("PPTX part already exists: {new_part}")));
    }
    let source = parts
        .get(&locator.part)
        .ok_or_else(|| ConvertError::MissingPart { part: locator.part.clone() })?
        .clone();
    let rels = text_part(&parts, &source_rels)?;
    let copied_rels = remove_relationship_type(rels, NOTES_REL)?;
    let types = text_part(&parts, "[Content_Types].xml")?;
    let type_override = format!(
        "<Override PartName=\"/{new_part}\" ContentType=\"application/vnd.openxmlformats-officedocument.presentationml.slide+xml\"/>"
    );
    let changed_types = insert_before_end(types, "Types", &type_override)?;
    let pres_rels_part = "ppt/_rels/presentation.xml.rels";
    let pres_rels = text_part(&parts, pres_rels_part)?;
    let rid = first_free_rid(pres_rels);
    let relationship = format!(
        "<Relationship Id=\"{rid}\" Type=\"{SLIDE_REL}\" Target=\"slides/slide{new_slide_number}.xml\"/>"
    );
    let changed_pres_rels = insert_before_end(pres_rels, "Relationships", &relationship)?;
    let presentation = text_part(&parts, "ppt/presentation.xml")?;
    let slide_id = format!("<p:sldId id=\"{}\" r:id=\"{rid}\"/>", escape_xml(new_slide_id));
    let changed_presentation = insert_before_end(presentation, "p:sldIdLst", &slide_id)?;
    finish_changes(
        bytes,
        BTreeMap::from([
            (new_part, source),
            (new_rels, copied_rels.into_bytes()),
            ("[Content_Types].xml".into(), changed_types.into_bytes()),
            (pres_rels_part.into(), changed_pres_rels.into_bytes()),
            ("ppt/presentation.xml".into(), changed_presentation.into_bytes()),
        ]),
        "slide duplication",
    )
}

/// Move a slide within presentation order without renaming its package part.
pub fn pptx_reorder_slide(
    bytes: &[u8],
    from_position: usize,
    to_position: usize,
) -> Result<(Vec<u8>, PreservationLedger), ConvertError> {
    let parts = archive_selected_parts(bytes, &["ppt/presentation.xml"])?;
    let presentation = text_part(&parts, "ppt/presentation.xml")?;
    let (start, end) = child_tag_range(presentation, "p:sldIdLst")
        .ok_or_else(|| ConvertError::malformed("PPTX presentation has no slide list"))?;
    let list = &presentation[start..end];
    let slides = xml_elements(list, "p:sldId")?;
    if from_position == 0
        || to_position == 0
        || from_position > slides.len()
        || to_position > slides.len()
    {
        return Err(ConvertError::Unsupported(
            "slide positions are outside the presentation".into(),
        ));
    }
    if from_position == to_position {
        return pptx_noop(bytes);
    }
    let first = list.find(slides[0]).unwrap();
    let last_element = slides.last().unwrap();
    let last = list.rfind(last_element).unwrap() + last_element.len();
    let mut ordered: Vec<String> = slides.into_iter().map(str::to_string).collect();
    let moved = ordered.remove(from_position - 1);
    ordered.insert(to_position - 1, moved);
    let rebuilt = format!("{}{}{}", &list[..first], ordered.concat(), &list[last..]);
    finish_changes(
        bytes,
        BTreeMap::from([(
            "ppt/presentation.xml".into(),
            replace_range(presentation, start, end, &rebuilt).into_bytes(),
        )]),
        "slide reorder",
    )
}

/// Remove a reader-addressed slide and its package relationship.
///
/// Related parts are preserved unless they are the slide relationship part;
/// this avoids deleting media, layouts, charts, or notes which another part
/// may share. Package normalization may remove proven orphans separately.
pub fn pptx_remove_slide(
    bytes: &[u8],
    locator: &SourceLocator,
) -> Result<(Vec<u8>, PreservationLedger), ConvertError> {
    require_locator(locator, &[SourceNodeKind::Slide])?;
    let parts = archive_selected_parts(
        bytes,
        &["ppt/_rels/presentation.xml.rels", "ppt/presentation.xml", "[Content_Types].xml"],
    )?;
    let pres_rels_part = "ppt/_rels/presentation.xml.rels";
    let pres_rels = text_part(&parts, pres_rels_part)?;
    let target = locator.part.strip_prefix("ppt/").unwrap_or(&locator.part);
    let (rid, changed_rels) = remove_relationship_by_target(pres_rels, target)?;
    let presentation = text_part(&parts, "ppt/presentation.xml")?;
    let changed_presentation =
        remove_elements_with_attribute(presentation, "p:sldId", "r:id", &rid)?;
    let types = text_part(&parts, "[Content_Types].xml")?;
    let changed_types = remove_elements_with_attribute(
        types,
        "Override",
        "PartName",
        &format!("/{}", locator.part),
    )?;
    finish_changes_with_removals(
        bytes,
        BTreeMap::from([
            (pres_rels_part.into(), changed_rels.into_bytes()),
            ("ppt/presentation.xml".into(), changed_presentation.into_bytes()),
            ("[Content_Types].xml".into(), changed_types.into_bytes()),
        ]),
        &[locator.part.clone(), rels_part_for(&locator.part)],
        "slide removal",
    )
}

/// Remove stale PowerPoint revision and changes parts and their declarations.
pub fn pptx_strip_revision_tracking(
    bytes: &[u8],
) -> Result<(Vec<u8>, PreservationLedger), ConvertError> {
    let rels_part = "ppt/_rels/presentation.xml.rels";
    let parts = archive_selected_parts(bytes, &[rels_part, "[Content_Types].xml"])?;
    let source_rels = text_part(&parts, rels_part)?;
    let type_needle = " Type=\"";
    let target_needle = " Target=\"";
    let mut removed = Vec::new();
    let mut rels = String::with_capacity(source_rels.len());
    let mut cursor = 0;
    for (start, end) in element_ranges(source_rels, "Relationship")? {
        let relationship = &source_rels[start..end];
        let rel_type = attribute_by_needle(relationship, type_needle).unwrap_or_default();
        if !rel_type.ends_with("/changesInfo") && !rel_type.ends_with("/revisionInfo") {
            continue;
        }
        if let Some(target) = attribute_by_needle(relationship, target_needle) {
            removed.push(resolve_part("ppt/presentation.xml", target)?);
        }
        rels.push_str(&source_rels[cursor..start]);
        cursor = end;
    }
    if removed.is_empty() {
        return pptx_noop(bytes);
    }
    rels.push_str(&source_rels[cursor..]);
    let declarations: Vec<String> = removed.iter().map(|part| format!("/{part}")).collect();
    let types = remove_elements_with_attribute_in(
        text_part(&parts, "[Content_Types].xml")?,
        "Override",
        "PartName",
        &declarations.iter().map(String::as_str).collect(),
    )?;
    let mut removals = removed.clone();
    removals.extend(removed.iter().map(|part| rels_part_for(part)));
    finish_changes_with_removals(
        bytes,
        BTreeMap::from([
            (rels_part.into(), rels.into_bytes()),
            ("[Content_Types].xml".into(), types.into_bytes()),
        ]),
        &removals,
        "revision tracking removal",
    )
}

/// Import one slide from another presentation that uses the same layouts and masters.
/// Embedded media and notes are copied with collision-free package names.
pub fn pptx_import_slide(
    target_bytes: &[u8],
    source_bytes: &[u8],
    source_locator: &SourceLocator,
) -> Result<(Vec<u8>, PreservationLedger), ConvertError> {
    require_locator(source_locator, &[SourceNodeKind::Slide])?;
    let source_rels_part = rels_part_for(&source_locator.part);
    let heads = archive_selected_parts(
        source_bytes,
        &[source_locator.part.as_str(), source_rels_part.as_str()],
    )?;
    let source_slide = heads
        .get(&source_locator.part)
        .ok_or_else(|| ConvertError::MissingPart { part: source_locator.part.clone() })?
        .clone();

    // What the source slide relates to, addressed by where its relationship
    // part states the target, so the rewritten part is built in one pass.
    let source_rels = match heads.get(&source_rels_part) {
        Some(bytes) => Some(std::str::from_utf8(bytes).map_err(|_| {
            ConvertError::malformed_part(&source_rels_part, "XML part is not UTF-8")
        })?),
        None => None,
    };
    let mut media_links: Vec<(usize, usize, String)> = Vec::new();
    let mut notes_links: Vec<(usize, usize, String)> = Vec::new();
    if let Some(rels) = source_rels {
        let type_needle = " Type=\"";
        let target_needle = " Target=\"";
        for (start, end) in element_ranges(rels, "Relationship")? {
            let relationship = &rels[start..end];
            let rel_type = attribute_by_needle(relationship, type_needle).unwrap_or_default();
            let image = rel_type.ends_with("/image") || rel_type.ends_with("/media");
            if !image && !rel_type.ends_with("/notesSlide") {
                continue;
            }
            let Some(at) = relationship.find(target_needle) else { continue };
            let value_start = start + at + target_needle.len();
            let Some(length) = rels[value_start..].find('"') else { continue };
            let part =
                resolve_part(&source_locator.part, &rels[value_start..value_start + length])?;
            let link = (value_start, value_start + length, part);
            if image { media_links.push(link) } else { notes_links.push(link) }
        }
    }

    // Second source pass: inflate only the parts those relationships name.
    let notes_rels_parts: Vec<String> =
        notes_links.iter().map(|(_, _, part)| rels_part_for(part)).collect();
    let mut wanted: Vec<&str> =
        media_links.iter().chain(notes_links.iter()).map(|(_, _, part)| part.as_str()).collect();
    wanted.extend(notes_rels_parts.iter().map(String::as_str));
    let carried = archive_selected_parts(source_bytes, &wanted)?;

    // Target pass: the package lists, plus only the media that could match an
    // imported image byte for byte, which is media of exactly its length.
    let imported_lengths: std::collections::HashSet<u64> = media_links
        .iter()
        .filter_map(|(_, _, part)| carried.get(part))
        .map(|bytes| bytes.len() as u64)
        .collect();
    let target = archive_read(target_bytes, |name, size| {
        name == "ppt/presentation.xml"
            || name == "ppt/_rels/presentation.xml.rels"
            || name == "[Content_Types].xml"
            || (name.starts_with("ppt/media/") && imported_lengths.contains(&size))
    })?;
    let mut media_index: std::collections::HashMap<(usize, u64), &str> =
        std::collections::HashMap::new();
    for (name, bytes) in &target.parts {
        if name.starts_with("ppt/media/") {
            media_index.entry((bytes.len(), content_hash(bytes))).or_insert(name.as_str());
        }
    }

    let new_slide_number = next_number(&target.entries, "ppt/slides/slide", ".xml");
    let new_slide_part = format!("ppt/slides/slide{new_slide_number}.xml");
    let mut next_notes = next_number(&target.entries, "ppt/notesSlides/notesSlide", ".xml");
    let mut next_media: std::collections::HashMap<String, u32> = std::collections::HashMap::new();
    let mut imported_media: std::collections::HashMap<(usize, u64), String> =
        std::collections::HashMap::new();
    let mut changes = BTreeMap::from([(new_slide_part.clone(), source_slide)]);
    let mut retargets: Vec<(usize, usize, String)> = Vec::new();

    for (start, end, source_media) in &media_links {
        let Some(media_bytes) = carried.get(source_media) else { continue };
        let key = (media_bytes.len(), content_hash(media_bytes));
        let existing = media_index
            .get(&key)
            .filter(|part| target.parts.get(**part).is_some_and(|bytes| bytes == media_bytes))
            .map(|part| part.to_string())
            .or_else(|| imported_media.get(&key).cloned());
        let target_media = match existing {
            Some(part) => part,
            None => {
                let suffix =
                    source_media.rsplit_once('.').map(|(_, ext)| ext).unwrap_or("bin").to_string();
                let number = next_media.entry(suffix.clone()).or_insert_with(|| {
                    next_number(&target.entries, "ppt/media/image", &format!(".{suffix}"))
                });
                let part = format!("ppt/media/image{number}.{suffix}");
                *number += 1;
                imported_media.insert(key, part.clone());
                part
            }
        };
        changes.entry(target_media.clone()).or_insert_with(|| media_bytes.clone());
        retargets.push((
            *start,
            *end,
            format!("../media/{}", target_media.rsplit('/').next().unwrap()),
        ));
    }

    for (start, end, source_notes) in &notes_links {
        let Some(notes_bytes) = carried.get(source_notes) else { continue };
        let notes_number = next_notes;
        next_notes += 1;
        let new_notes = format!("ppt/notesSlides/notesSlide{notes_number}.xml");
        changes.insert(new_notes.clone(), notes_bytes.clone());
        let source_notes_rels = rels_part_for(source_notes);
        if let Some(notes_rels) = carried.get(&source_notes_rels) {
            let notes_rels = std::str::from_utf8(notes_rels)
                .map_err(|_| {
                    ConvertError::malformed_part(&source_notes_rels, "XML part is not UTF-8")
                })?
                .replace(
                    &format!("../slides/{}", source_locator.part.rsplit('/').next().unwrap()),
                    &format!("../slides/slide{new_slide_number}.xml"),
                );
            changes.insert(rels_part_for(&new_notes), notes_rels.into_bytes());
        }
        retargets.push((*start, *end, format!("../notesSlides/notesSlide{notes_number}.xml")));
    }

    if let Some(rels) = source_rels {
        retargets.sort_by_key(|(start, _, _)| *start);
        let mut rebuilt = String::with_capacity(rels.len());
        let mut cursor = 0;
        for (start, end, value) in &retargets {
            rebuilt.push_str(&rels[cursor..*start]);
            rebuilt.push_str(value);
            cursor = *end;
        }
        rebuilt.push_str(&rels[cursor..]);
        changes.insert(rels_part_for(&new_slide_part), rebuilt.into_bytes());
    }

    let target = target.parts;
    let pres_rels_part = "ppt/_rels/presentation.xml.rels";
    let pres_rels = text_part(&target, pres_rels_part)?;
    let rid = first_free_rid(pres_rels);
    let relationship = format!(
        "<Relationship Id=\"{rid}\" Type=\"{SLIDE_REL}\" Target=\"slides/slide{new_slide_number}.xml\"/>"
    );
    changes.insert(
        pres_rels_part.into(),
        insert_before_end(pres_rels, "Relationships", &relationship)?.into_bytes(),
    );
    let presentation = text_part(&target, "ppt/presentation.xml")?;
    let new_id = xml_elements(presentation, "p:sldId")?
        .iter()
        .filter_map(|node| attribute_value(node, "id")?.parse::<u32>().ok())
        .max()
        .unwrap_or(255)
        + 1;
    changes.insert(
        "ppt/presentation.xml".into(),
        insert_before_end(
            presentation,
            "p:sldIdLst",
            &format!("<p:sldId id=\"{new_id}\" r:id=\"{rid}\"/>"),
        )?
        .into_bytes(),
    );
    let mut types = text_part(&target, "[Content_Types].xml")?.to_string();
    types = insert_before_end(
        &types,
        "Types",
        &format!(
            "<Override PartName=\"/{new_slide_part}\" ContentType=\"application/vnd.openxmlformats-officedocument.presentationml.slide+xml\"/>"
        ),
    )?;
    for part in changes.keys().filter(|part| part.starts_with("ppt/notesSlides/notesSlide")) {
        types = insert_before_end(
            &types,
            "Types",
            &format!(
                "<Override PartName=\"/{part}\" ContentType=\"application/vnd.openxmlformats-officedocument.presentationml.notesSlide+xml\"/>"
            ),
        )?;
    }
    changes.insert("[Content_Types].xml".into(), types.into_bytes());
    finish_changes(target_bytes, changes, "cross-package slide import")
}

/// The first unused number in a `prefix{n}suffix` family, from one scan of the
/// package directory.
fn next_number(entries: &[(String, u64)], prefix: &str, suffix: &str) -> u32 {
    entries
        .iter()
        .filter_map(|(part, _)| {
            part.strip_prefix(prefix)?.strip_suffix(suffix)?.parse::<u32>().ok()
        })
        .max()
        .unwrap_or(0)
        + 1
}

/// FNV-1a over a part's bytes, used to find an identical media part in one lookup.
fn content_hash(bytes: &[u8]) -> u64 {
    let mut hash = 0xcbf29ce484222325u64;
    for byte in bytes {
        hash ^= u64::from(*byte);
        hash = hash.wrapping_mul(0x100000001b3);
    }
    hash
}

/// Rename slide and notes parts contiguously in presentation order.
pub fn pptx_compact_slide_part_names(
    bytes: &[u8],
) -> Result<(Vec<u8>, PreservationLedger), ConvertError> {
    let original = archive_parts(bytes)?;
    let presentation = text_part(&original, "ppt/presentation.xml")?;
    let pres_rels = text_part(&original, "ppt/_rels/presentation.xml.rels")?;
    let mut slide_renames = BTreeMap::new();
    for (index, slide_id) in xml_elements(presentation, "p:sldId")?.iter().enumerate() {
        let rid = attribute_value(slide_id, "r:id")
            .ok_or_else(|| ConvertError::malformed("slide id has no relationship id"))?;
        let target = relationship_target(pres_rels, &rid, Some(SLIDE_REL))?;
        let old = resolve_part("ppt/presentation.xml", &target)?;
        slide_renames.insert(old, format!("ppt/slides/slide{}.xml", index + 1));
    }
    let mut notes_renames = BTreeMap::new();
    for (old_slide, new_slide) in &slide_renames {
        let old_rels = rels_part_for(old_slide);
        let Some(rels_bytes) = original.get(&old_rels) else { continue };
        let rels = std::str::from_utf8(rels_bytes)
            .map_err(|_| ConvertError::malformed_part(&old_rels, "XML part is not UTF-8"))?;
        for relationship in xml_elements(rels, "Relationship")? {
            if !attribute_value(relationship, "Type")
                .is_some_and(|kind| kind.ends_with("/notesSlide"))
            {
                continue;
            }
            let target = attribute_value(relationship, "Target").unwrap();
            let old_notes = resolve_part(old_slide, &target)?;
            let number = new_slide
                .strip_prefix("ppt/slides/slide")
                .and_then(|value| value.strip_suffix(".xml"))
                .unwrap();
            notes_renames.insert(old_notes, format!("ppt/notesSlides/notesSlide{number}.xml"));
        }
    }
    if slide_renames.iter().all(|(old, new)| old == new)
        && notes_renames.iter().all(|(old, new)| old == new)
    {
        return pptx_noop(bytes);
    }
    let mut output_parts = original.clone();
    for old in slide_renames.keys().chain(notes_renames.keys()) {
        output_parts.remove(old);
        output_parts.remove(&rels_part_for(old));
    }
    for (old, new) in slide_renames.iter().chain(notes_renames.iter()) {
        if let Some(value) = original.get(old) {
            output_parts.insert(new.clone(), value.clone());
        }
        if let Some(value) = original.get(&rels_part_for(old)) {
            output_parts.insert(rels_part_for(new), value.clone());
        }
    }
    let mut rels = pres_rels.to_string();
    let mut types = text_part(&original, "[Content_Types].xml")?.to_string();
    for (old, new) in slide_renames.iter().chain(notes_renames.iter()) {
        rels = rels.replace(
            &format!("Target=\"{}\"", old.strip_prefix("ppt/").unwrap_or(old)),
            &format!("Target=\"{}\"", new.strip_prefix("ppt/").unwrap_or(new)),
        );
        types = types.replace(&format!("PartName=\"/{old}\""), &format!("PartName=\"/{new}\""));
    }
    output_parts.insert("ppt/_rels/presentation.xml.rels".into(), rels.into_bytes());
    output_parts.insert("[Content_Types].xml".into(), types.into_bytes());
    for (old_slide, new_slide) in &slide_renames {
        let new_rels_part = rels_part_for(new_slide);
        if let Some(rels_bytes) = output_parts.get(&new_rels_part).cloned() {
            let mut rels = String::from_utf8(rels_bytes).map_err(|_| {
                ConvertError::malformed_part(&new_rels_part, "XML part is not UTF-8")
            })?;
            for (old_notes, new_notes) in &notes_renames {
                rels = rels.replace(
                    &format!("../notesSlides/{}", old_notes.rsplit('/').next().unwrap()),
                    &format!("../notesSlides/{}", new_notes.rsplit('/').next().unwrap()),
                );
            }
            output_parts.insert(new_rels_part, rels.into_bytes());
        }
        let _ = old_slide;
    }
    for (old_notes, new_notes) in &notes_renames {
        let new_rels_part = rels_part_for(new_notes);
        if let Some(rels_bytes) = output_parts.get(&new_rels_part).cloned() {
            let mut rels = String::from_utf8(rels_bytes).map_err(|_| {
                ConvertError::malformed_part(&new_rels_part, "XML part is not UTF-8")
            })?;
            for (old_slide, new_slide) in &slide_renames {
                rels = rels.replace(
                    &format!("../slides/{}", old_slide.rsplit('/').next().unwrap()),
                    &format!("../slides/{}", new_slide.rsplit('/').next().unwrap()),
                );
            }
            output_parts.insert(new_rels_part, rels.into_bytes());
        }
        let _ = old_notes;
    }
    let output = write_archive_parts(&output_parts)?;
    to_document_with_source(&output, Format::Pptx)?;
    let entries = output_parts
        .keys()
        .map(|part| PreservationEntry {
            part: part.clone(),
            byte_identical: original.get(part) == output_parts.get(part),
            reason: if original.get(part) == output_parts.get(part) {
                String::new()
            } else {
                "slide part normalization".into()
            },
        })
        .collect();
    Ok((output, PreservationLedger { entries }))
}

fn require_locator(locator: &SourceLocator, kinds: &[SourceNodeKind]) -> Result<(), ConvertError> {
    if locator.format != "pptx" || !kinds.contains(&locator.kind) {
        return Err(ConvertError::Unsupported(
            "operation requires a matching reader-produced PPTX locator".into(),
        ));
    }
    Ok(())
}

fn edit_locator_part<F>(
    bytes: &[u8],
    locator: &SourceLocator,
    reason: &str,
    edit: F,
) -> Result<(Vec<u8>, PreservationLedger), ConvertError>
where
    F: FnOnce(&str) -> Result<String, ConvertError>,
{
    let parts = archive_selected_parts(bytes, &[locator.part.as_str()])?;
    let xml = text_part(&parts, &locator.part)?;
    let changed = edit(xml)?;
    finish_changes(bytes, BTreeMap::from([(locator.part.clone(), changed.into_bytes())]), reason)
}

fn edit_shape_text_body<F>(
    bytes: &[u8],
    locator: &SourceLocator,
    reason: &str,
    edit: F,
) -> Result<(Vec<u8>, PreservationLedger), ConvertError>
where
    F: FnOnce(&str) -> Result<String, ConvertError>,
{
    edit_locator_part(bytes, locator, reason, |xml| {
        let (shape_start, shape_end) = shape_range(xml, locator)?;
        let shape = &xml[shape_start..shape_end];
        let (start, end) = text_body_range(shape, locator)?;
        let body = edit(&shape[start..end])?;
        Ok(replace_range(xml, shape_start + start, shape_start + end, &body))
    })
}

fn finish_changes(
    bytes: &[u8],
    changes: BTreeMap<String, Vec<u8>>,
    reason: &str,
) -> Result<(Vec<u8>, PreservationLedger), ConvertError> {
    finish_changes_with_removals(bytes, changes, &[], reason)
}

/// Commit one change set and derive the ledger from it.
///
/// The ledger states, per output part, whether its bytes survived the edit. That
/// is exactly what the rewrite already knows: an untouched part is copied raw,
/// so only the parts in the change set can move.
fn finish_changes_with_removals(
    bytes: &[u8],
    changes: BTreeMap<String, Vec<u8>>,
    removals: &[String],
    reason: &str,
) -> Result<(Vec<u8>, PreservationLedger), ConvertError> {
    let (output, rewrite) = rewrite_archive_raw(bytes, &changes, removals)?;
    let mut entries: Vec<_> = rewrite
        .parts
        .iter()
        .map(|part| {
            let identical = !rewrite.changed.contains(part);
            PreservationEntry {
                part: part.clone(),
                byte_identical: identical,
                reason: if identical { String::new() } else { reason.into() },
            }
        })
        .collect();
    entries.extend(rewrite.removed.iter().map(|part| PreservationEntry {
        part: part.clone(),
        byte_identical: false,
        reason: reason.into(),
    }));
    Ok((output, PreservationLedger { entries }))
}

fn text_part<'a>(
    parts: &'a BTreeMap<String, Vec<u8>>,
    part: &str,
) -> Result<&'a str, ConvertError> {
    let bytes = parts.get(part).ok_or_else(|| ConvertError::MissingPart { part: part.into() })?;
    std::str::from_utf8(bytes)
        .map_err(|_| ConvertError::malformed_part(part, "XML part is not UTF-8"))
}

fn shape_range(xml: &str, locator: &SourceLocator) -> Result<(usize, usize), ConvertError> {
    let id = locator
        .native_id
        .as_deref()
        .ok_or_else(|| ConvertError::Unsupported("PPTX locator has no native shape id".into()))?;
    for tag in ["p:sp", "p:cxnSp", "p:graphicFrame", "p:pic", "p:grpSp"] {
        let mut cursor = 0;
        while let Some(relative) = xml[cursor..].find(&format!("<{tag}")) {
            let start = cursor + relative;
            if !matches!(
                xml.as_bytes().get(start + tag.len() + 1),
                Some(b'>') | Some(b' ') | Some(b'\t') | Some(b'\r') | Some(b'\n')
            ) {
                cursor = start + tag.len() + 1;
                continue;
            }
            let closing = format!("</{tag}>");
            let end = xml[start..]
                .find(&closing)
                .map(|v| start + v + closing.len())
                .ok_or_else(|| ConvertError::malformed("PPTX shape is not closed"))?;
            let candidate = &xml[start..end];
            if candidate
                .find("<p:cNvPr")
                .and_then(|at| {
                    let end = at + candidate[at..].find('>').unwrap_or(0) + 1;
                    attribute_value(&candidate[at..end], "id")
                })
                .as_deref()
                == Some(id)
            {
                return Ok((start, end));
            }
            cursor = end;
        }
    }
    Err(ConvertError::Unsupported(format!("PPTX shape id {id} no longer resolves")))
}

fn nth_paragraph_range(xml: &str, locator: &SourceLocator) -> Result<(usize, usize), ConvertError> {
    let (shape_start, shape_end) = shape_range(xml, locator)?;
    let shape = &xml[shape_start..shape_end];
    let (body_start, body_end) = text_body_range(shape, locator)?;
    let body = &shape[body_start..body_end];
    let index = *locator
        .path
        .last()
        .ok_or_else(|| ConvertError::malformed("PPTX paragraph locator has no index"))?
        as usize;
    let mut cursor = 0;
    let mut found = 0;
    while let Some(at) = body[cursor..].find("<a:p") {
        let start = cursor + at;
        if body.as_bytes().get(start + 4).is_some_and(|b| b.is_ascii_alphabetic()) {
            cursor = start + 4;
            continue;
        }
        let end = if body[start..].starts_with("<a:p/>") {
            start + 6
        } else {
            body[start..]
                .find("</a:p>")
                .map(|v| start + v + 6)
                .ok_or_else(|| ConvertError::malformed("PPTX paragraph is not closed"))?
        };
        if found == index {
            return Ok((shape_start + body_start + start, shape_start + body_start + end));
        }
        found += 1;
        cursor = end;
    }
    Err(ConvertError::Unsupported("PPTX paragraph locator no longer resolves".into()))
}

/// Resolve the exact text body recorded in a locator. Plain shapes have one
/// `p:txBody`; table frames have one `a:txBody` per addressable cell.
fn text_body_range(shape: &str, locator: &SourceLocator) -> Result<(usize, usize), ConvertError> {
    let body_index = locator.path.get(2).copied().unwrap_or(0) as usize;
    let mut bodies = Vec::new();
    for (opening, closing) in [("<p:txBody", "</p:txBody>"), ("<a:txBody", "</a:txBody>")] {
        let mut cursor = 0;
        while let Some(relative) = shape[cursor..].find(opening) {
            let start = cursor + relative;
            let end = shape[start..]
                .find(closing)
                .map(|value| start + value + closing.len())
                .ok_or_else(|| ConvertError::malformed(format!("unclosed {opening}")))?;
            bodies.push((start, end));
            cursor = end;
        }
    }
    bodies.sort_unstable_by_key(|range| range.0);
    bodies.get(body_index).copied().ok_or_else(|| {
        ConvertError::Unsupported("PPTX text-body locator no longer resolves".into())
    })
}

fn xml_elements<'a>(xml: &'a str, tag: &str) -> Result<Vec<&'a str>, ConvertError> {
    Ok(element_ranges(xml, tag)?.into_iter().map(|(start, end)| &xml[start..end]).collect())
}

/// Byte ranges of every `tag` element, so a caller can rewrite them in one pass.
fn element_ranges(xml: &str, tag: &str) -> Result<Vec<(usize, usize)>, ConvertError> {
    let mut elements = Vec::new();
    let mut cursor = 0;
    let opening = format!("<{tag}");
    let closing = format!("</{tag}>");
    while let Some(relative) = xml[cursor..].find(&opening) {
        let start = cursor + relative;
        if xml.as_bytes().get(start + opening.len()).is_some_and(|byte| byte.is_ascii_alphabetic())
        {
            cursor = start + opening.len();
            continue;
        }
        let open_end = xml[start..]
            .find('>')
            .map(|value| start + value + 1)
            .ok_or_else(|| ConvertError::malformed(format!("malformed {tag}")))?;
        let end = if xml.as_bytes().get(open_end.saturating_sub(2)) == Some(&b'/') {
            open_end
        } else {
            xml[start..]
                .find(&closing)
                .map(|value| start + value + closing.len())
                .ok_or_else(|| ConvertError::malformed(format!("unclosed {tag}")))?
        };
        elements.push((start, end));
        cursor = end;
    }
    Ok(elements)
}

fn optional_element<'a>(xml: &'a str, opening: &str, closing: &str) -> Option<&'a str> {
    let start = xml.find(opening)?;
    let end = xml[start..].find(closing)? + start + closing.len();
    Some(&xml[start..end])
}

fn optional_xml_child<'a>(xml: &'a str, tag: &str) -> Option<&'a str> {
    child_tag_range(xml, tag).map(|(s, e)| &xml[s..e])
}

fn child_tag_range(xml: &str, tag: &str) -> Option<(usize, usize)> {
    let start = xml.find(&format!("<{tag}"))?;
    let open_end = xml[start..].find('>')? + start + 1;
    if xml.as_bytes().get(open_end.wrapping_sub(2)) == Some(&b'/') {
        return Some((start, open_end));
    }
    let closing = format!("</{tag}>");
    let end = xml[start..].find(&closing)? + start + closing.len();
    Some((start, end))
}

fn start_tag_range(xml: &str, opening: &str) -> Result<(usize, usize), ConvertError> {
    let start =
        xml.find(opening).ok_or_else(|| ConvertError::Unsupported(format!("missing {opening}")))?;
    let end = xml[start..]
        .find('>')
        .map(|v| start + v + 1)
        .ok_or_else(|| ConvertError::malformed(format!("malformed {opening}")))?;
    Ok((start, end))
}

fn replace_range(source: &str, start: usize, end: usize, replacement: &str) -> String {
    format!("{}{}{}", &source[..start], replacement, &source[end..])
}

fn attribute_value(tag: &str, attribute: &str) -> Option<String> {
    attribute_by_needle(tag, &format!(" {attribute}=\"")).map(str::to_string)
}

/// Read an attribute with a needle the caller built once, for loops over elements.
fn attribute_by_needle<'a>(tag: &'a str, needle: &str) -> Option<&'a str> {
    let start = tag.find(needle)? + needle.len();
    let end = tag[start..].find('"')? + start;
    Some(&tag[start..end])
}

fn set_attribute(tag: &str, attribute: &str, value: Option<&str>) -> String {
    let needle = format!(" {attribute}=\"");
    if let Some(start) = tag.find(&needle) {
        let value_start = start + needle.len();
        let end = tag[value_start..].find('"').unwrap() + value_start + 1;
        return replace_range(
            tag,
            start,
            end,
            value.map(|v| format!(" {attribute}=\"{}\"", escape_xml(v))).as_deref().unwrap_or(""),
        );
    }
    match value {
        Some(value) => {
            let at = tag.rfind("/>").or_else(|| tag.rfind('>')).unwrap();
            replace_range(tag, at, at, &format!(" {attribute}=\"{}\"", escape_xml(value)))
        }
        None => tag.into(),
    }
}

fn escape_xml(value: &str) -> String {
    value.replace('&', "&amp;").replace('<', "&lt;").replace('>', "&gt;").replace('"', "&quot;")
}

fn map_start_tags<F>(xml: &str, tag: &str, mut map: F) -> Result<String, ConvertError>
where
    F: FnMut(&str) -> String,
{
    let mut out = String::new();
    let mut cursor = 0;
    let needle = format!("<{tag}");
    while let Some(relative) = xml[cursor..].find(&needle) {
        let start = cursor + relative;
        let end = xml[start..]
            .find('>')
            .map(|v| start + v + 1)
            .ok_or_else(|| ConvertError::malformed(format!("malformed {tag}")))?;
        out.push_str(&xml[cursor..start]);
        out.push_str(&map(&xml[start..end]));
        cursor = end;
    }
    out.push_str(&xml[cursor..]);
    Ok(out)
}

fn map_elements<F>(xml: &str, tag: &str, mut map: F) -> Result<String, ConvertError>
where
    F: FnMut(&str) -> String,
{
    let mut out = String::new();
    let mut cursor = 0;
    let needle = format!("<{tag}");
    while let Some(relative) = xml[cursor..].find(&needle) {
        let start = cursor + relative;
        let open_end = xml[start..]
            .find('>')
            .map(|v| start + v + 1)
            .ok_or_else(|| ConvertError::malformed(format!("malformed {tag}")))?;
        let end = if xml.as_bytes().get(open_end - 2) == Some(&b'/') {
            open_end
        } else {
            let close = format!("</{tag}>");
            xml[start..]
                .find(&close)
                .map(|v| start + v + close.len())
                .ok_or_else(|| ConvertError::malformed(format!("unclosed {tag}")))?
        };
        out.push_str(&xml[cursor..start]);
        out.push_str(&map(&xml[start..end]));
        cursor = end;
    }
    out.push_str(&xml[cursor..]);
    Ok(out)
}

fn set_font_child(properties: &str, tag: &str, face: &str) -> String {
    if let Some((start, end)) = child_tag_range(properties, tag) {
        replace_range(
            properties,
            start,
            end,
            &set_attribute(&properties[start..end], "typeface", Some(face)),
        )
    } else {
        let owner = properties[1..].split([' ', '>', '/']).next().unwrap();
        if let Some(stripped) = properties.strip_suffix("/>") {
            let mut expanded = stripped.to_string();
            expanded.push('>');
            expanded.push_str(&format!("<{tag} typeface=\"{}\"/>", escape_xml(face)));
            expanded.push_str(&format!("</{owner}>"));
            return expanded;
        }
        insert_before_end(properties, owner, &format!("<{tag} typeface=\"{}\"/>", escape_xml(face)))
            .unwrap()
    }
}

fn remove_elements(xml: &str, tag: &str) -> Result<String, ConvertError> {
    map_elements(xml, tag, |_| String::new())
}

fn insert_before_end(xml: &str, tag: &str, insert: &str) -> Result<String, ConvertError> {
    let closing = format!("</{tag}>");
    let at =
        xml.rfind(&closing).ok_or_else(|| ConvertError::malformed(format!("missing {closing}")))?;
    Ok(replace_range(xml, at, at, insert))
}

fn rels_part_for(part: &str) -> String {
    let (dir, file) = part.rsplit_once('/').unwrap_or(("", part));
    format!("{dir}/_rels/{file}.rels")
}

fn relationship_target(
    rels: &str,
    id: &str,
    required_type: Option<&str>,
) -> Result<String, ConvertError> {
    for relationship in rels.split("<Relationship").skip(1) {
        let tag = &relationship[..relationship.find('>').unwrap_or(relationship.len())];
        if attribute_value(tag, "Id").as_deref() == Some(id)
            && required_type
                .is_none_or(|kind| attribute_value(tag, "Type").as_deref() == Some(kind))
        {
            return attribute_value(tag, "Target")
                .ok_or_else(|| ConvertError::malformed("relationship has no target"));
        }
    }
    Err(ConvertError::Unsupported(format!("relationship {id} no longer resolves")))
}

fn resolve_part(base: &str, target: &str) -> Result<String, ConvertError> {
    let mut components: Vec<&str> =
        base.rsplit_once('/').map(|(d, _)| d.split('/').collect()).unwrap_or_default();
    for part in target.split('/') {
        match part {
            "." | "" => {}
            ".." => {
                components
                    .pop()
                    .ok_or_else(|| ConvertError::malformed("relationship escapes package"))?;
            }
            value => components.push(value),
        }
    }
    Ok(components.join("/"))
}

fn remove_relationship_type(rels: &str, rel_type: &str) -> Result<String, ConvertError> {
    let mut output = rels.to_string();
    while let Some(type_at) = output.find(&format!("Type=\"{rel_type}\"")) {
        let start = output[..type_at]
            .rfind("<Relationship")
            .ok_or_else(|| ConvertError::malformed("relationship start missing"))?;
        let end = output[type_at..]
            .find("/>")
            .map(|v| type_at + v + 2)
            .ok_or_else(|| ConvertError::malformed("relationship end missing"))?;
        output = replace_range(&output, start, end, "");
    }
    Ok(output)
}

fn remove_relationship_by_target(
    rels: &str,
    target: &str,
) -> Result<(String, String), ConvertError> {
    for relationship in xml_elements(rels, "Relationship")? {
        if attribute_value(relationship, "Target").as_deref() == Some(target) {
            let rid = attribute_value(relationship, "Id")
                .ok_or_else(|| ConvertError::malformed("slide relationship has no id"))?;
            return Ok((rid, rels.replacen(relationship, "", 1)));
        }
    }
    Err(ConvertError::Unsupported(format!("slide relationship target {target} did not resolve")))
}

fn remove_elements_with_attribute(
    xml: &str,
    tag: &str,
    attribute: &str,
    value: &str,
) -> Result<String, ConvertError> {
    remove_elements_with_attribute_in(xml, tag, attribute, &std::iter::once(value).collect())
}

/// Remove every `tag` element whose `attribute` names one of `values`, in one pass.
fn remove_elements_with_attribute_in(
    xml: &str,
    tag: &str,
    attribute: &str,
    values: &std::collections::HashSet<&str>,
) -> Result<String, ConvertError> {
    let needle = format!(" {attribute}=\"");
    let mut output = String::with_capacity(xml.len());
    let mut cursor = 0;
    for (start, end) in element_ranges(xml, tag)? {
        if !attribute_by_needle(&xml[start..end], &needle).is_some_and(|v| values.contains(v)) {
            continue;
        }
        output.push_str(&xml[cursor..start]);
        cursor = end;
    }
    output.push_str(&xml[cursor..]);
    Ok(output)
}

fn first_free_rid(rels: &str) -> String {
    let needle = "Id=\"rId";
    let mut used = std::collections::HashSet::new();
    let mut cursor = 0;
    while let Some(at) = rels[cursor..].find(needle) {
        let start = cursor + at + needle.len();
        let digits = rels[start..].bytes().take_while(|byte| byte.is_ascii_digit()).count();
        if rels[start + digits..].starts_with('"')
            && let Ok(value) = rels[start..start + digits].parse::<u32>()
        {
            used.insert(value);
        }
        cursor = start + digits;
    }
    let mut candidate = 1u32;
    while used.contains(&candidate) {
        candidate += 1;
    }
    format!("rId{candidate}")
}

fn rewrite_paragraph(
    xml: &[u8],
    locator: &SourceLocator,
    pieces: &[(usize, String)],
) -> Result<Vec<u8>, ConvertError> {
    let source = std::str::from_utf8(xml)
        .map_err(|_| ConvertError::malformed("PPTX slide XML is not UTF-8"))?;
    let (start, end) = nth_paragraph_range(source, locator)?;
    let changed = rewrite_one_paragraph(&source.as_bytes()[start..end], pieces)?;
    let changed = std::str::from_utf8(&changed)
        .map_err(|_| ConvertError::malformed("edited PPTX shape XML is not UTF-8"))?;
    Ok(replace_range(source, start, end, changed).into_bytes())
}

fn rewrite_one_paragraph(xml: &[u8], pieces: &[(usize, String)]) -> Result<Vec<u8>, ConvertError> {
    let mut reader = Reader::from_reader(xml);
    reader.config_mut().trim_text(false);
    let start = loop {
        match reader.read_event().map_err(xml_error)? {
            Event::Start(start) if start.name().as_ref() == b"a:p" => break start.into_owned(),
            Event::Eof => return Err(ConvertError::malformed("PPTX paragraph did not resolve")),
            _ => {}
        }
    };
    let events = capture_element(&mut reader, start)?;
    let mut writer = Writer::new(Vec::new());
    writer.write_event(events[0].clone())?;
    write_preserved_paragraph(&mut writer, &events, pieces)?;
    writer.write_event(events.last().unwrap().clone())?;
    Ok(writer.into_inner())
}

fn capture_element(
    reader: &mut Reader<&[u8]>,
    start: BytesStart<'static>,
) -> Result<Vec<Event<'static>>, ConvertError> {
    let mut events = vec![Event::Start(start)];
    let mut depth = 1usize;
    while depth > 0 {
        let event = reader.read_event().map_err(xml_error)?.into_owned();
        match &event {
            Event::Start(_) => depth += 1,
            Event::End(_) => depth -= 1,
            Event::Eof => return Err(ConvertError::malformed("unterminated PPTX paragraph")),
            _ => {}
        }
        events.push(event);
    }
    Ok(events)
}

fn write_preserved_paragraph(
    writer: &mut Writer<Vec<u8>>,
    events: &[Event<'static>],
    pieces: &[(usize, String)],
) -> Result<(), ConvertError> {
    let mut prefix = Vec::new();
    let mut suffix = Vec::new();
    let mut runs: Vec<Vec<Event<'static>>> = Vec::new();
    let mut index = 1usize;
    while index + 1 < events.len() {
        match &events[index] {
            Event::Start(start) if start.name().as_ref() == b"a:r" => {
                let mut run = vec![events[index].clone()];
                let mut depth = 1usize;
                index += 1;
                while depth > 0 {
                    let event = events[index].clone();
                    match &event {
                        Event::Start(_) => depth += 1,
                        Event::End(_) => depth -= 1,
                        _ => {}
                    }
                    run.push(event);
                    index += 1;
                }
                runs.push(run);
                continue;
            }
            Event::Start(start) if start.name().as_ref() == b"a:endParaRPr" => {
                let end_properties = capture_events(events, &mut index)?;
                suffix.extend(end_properties);
                continue;
            }
            Event::Empty(empty) if empty.name().as_ref() == b"a:endParaRPr" => {
                suffix.push(events[index].clone());
            }
            event => prefix.push(event.clone()),
        }
        index += 1;
    }
    for event in prefix {
        writer.write_event(event)?;
    }
    for (run_index, text) in pieces {
        let run = runs
            .get(*run_index)
            .ok_or_else(|| ConvertError::malformed("canonical marker names a missing PPTX run"))?;
        write_run_with_text(writer, run, text)?;
    }
    for event in suffix {
        writer.write_event(event)?;
    }
    Ok(())
}

fn capture_events(
    events: &[Event<'static>],
    index: &mut usize,
) -> Result<Vec<Event<'static>>, ConvertError> {
    let mut captured = vec![events[*index].clone()];
    let mut depth = 1usize;
    *index += 1;
    while depth > 0 {
        let event = events
            .get(*index)
            .ok_or_else(|| ConvertError::malformed("unterminated PPTX child element"))?
            .clone();
        match &event {
            Event::Start(_) => depth += 1,
            Event::End(_) => depth -= 1,
            _ => {}
        }
        captured.push(event);
        *index += 1;
    }
    Ok(captured)
}

fn write_run_with_text(
    writer: &mut Writer<Vec<u8>>,
    events: &[Event<'static>],
    text: &str,
) -> Result<(), ConvertError> {
    let mut in_text = false;
    let mut wrote = false;
    for event in events {
        match event {
            Event::Start(start) if start.name().as_ref() == b"a:t" => {
                in_text = true;
                writer.write_event(event.clone())?;
                writer.write_event(Event::Text(BytesText::new(text)))?;
                wrote = true;
            }
            Event::End(end) if end.name().as_ref() == b"a:t" => {
                in_text = false;
                writer.write_event(event.clone())?;
            }
            Event::Text(_) if in_text => {}
            _ => writer.write_event(event.clone())?,
        }
    }
    if !wrote {
        return Err(ConvertError::Unsupported("PPTX run has no text node".into()));
    }
    Ok(())
}

pub(crate) fn archive_parts(bytes: &[u8]) -> Result<BTreeMap<String, Vec<u8>>, ConvertError> {
    Ok(archive_read(bytes, |_, _| true)?.parts)
}

/// Every package entry, plus the inflated bytes of the wanted ones.
struct ArchiveRead {
    /// Name and uncompressed length of every entry, read from the directory.
    entries: Vec<(String, u64)>,
    /// Only the parts the caller asked for.
    parts: BTreeMap<String, Vec<u8>>,
}

/// Read one archive once. `want` decides, from an entry's name and uncompressed
/// length, whether that entry is inflated; every other entry costs only its
/// directory record.
fn archive_read<F>(bytes: &[u8], mut want: F) -> Result<ArchiveRead, ConvertError>
where
    F: FnMut(&str, u64) -> bool,
{
    let mut archive = zip::ZipArchive::new(Cursor::new(bytes)).map_err(|error| {
        ConvertError::malformed(format!("not a readable PPTX archive: {error}"))
    })?;
    let mut entries = Vec::with_capacity(archive.len());
    let mut parts = BTreeMap::new();
    for index in 0..archive.len() {
        let (name, size) = {
            let file = archive.by_index_raw(index).map_err(zip_error)?;
            if file.is_dir() {
                continue;
            }
            (file.name().to_string(), file.size())
        };
        if want(&name, size) {
            let mut part = Vec::with_capacity(size as usize);
            archive.by_index(index).map_err(zip_error)?.read_to_end(&mut part)?;
            parts.insert(name.clone(), part);
        }
        entries.push((name, size));
    }
    entries.sort();
    Ok(ArchiveRead { entries, parts })
}

/// Inflate only the named parts. Absent names are simply missing from the result.
fn archive_selected_parts(
    bytes: &[u8],
    wanted: &[&str],
) -> Result<BTreeMap<String, Vec<u8>>, ConvertError> {
    let wanted: std::collections::BTreeSet<&str> = wanted.iter().copied().collect();
    Ok(archive_read(bytes, |name, _| wanted.contains(name))?.parts)
}

/// What one raw rewrite did, which is the whole evidence a ledger needs.
struct ArchiveRewrite {
    /// Every part the output package holds.
    parts: std::collections::BTreeSet<String>,
    /// Output parts whose bytes differ from the input's.
    changed: std::collections::BTreeSet<String>,
    /// Requested removals that the input actually held, in request order.
    removed: Vec<String>,
}

/// Apply changes and removals, copying every untouched entry's stored bytes
/// without inflating or re-deflating them. Only changed parts are inflated, and
/// only to record whether their bytes really moved.
fn rewrite_archive_raw(
    bytes: &[u8],
    changes: &BTreeMap<String, Vec<u8>>,
    removals: &[String],
) -> Result<(Vec<u8>, ArchiveRewrite), ConvertError> {
    let dropped: std::collections::BTreeSet<&str> = removals.iter().map(String::as_str).collect();
    let mut input = zip::ZipArchive::new(Cursor::new(bytes)).map_err(zip_error)?;
    let mut output = zip::ZipWriter::new(Cursor::new(Vec::new()));
    let mut parts = std::collections::BTreeSet::new();
    let mut changed = std::collections::BTreeSet::new();
    let mut removed = std::collections::BTreeSet::new();
    for index in 0..input.len() {
        let file = input.by_index_raw(index).map_err(zip_error)?;
        let name = file.name().to_string();
        let options = zip::write::SimpleFileOptions::default()
            .compression_method(file.compression())
            .last_modified_time(file.last_modified().unwrap_or_default());
        if file.is_dir() {
            drop(file);
            output.add_directory(name, options).map_err(zip_error)?;
            continue;
        }
        if dropped.contains(name.as_str()) {
            drop(file);
            removed.insert(name);
            continue;
        }
        match changes.get(&name) {
            Some(replacement) => {
                drop(file);
                let mut before = Vec::new();
                input.by_index(index).map_err(zip_error)?.read_to_end(&mut before)?;
                if &before != replacement {
                    changed.insert(name.clone());
                }
                output.start_file(name.as_str(), options).map_err(zip_error)?;
                output.write_all(replacement)?;
            }
            None => output.raw_copy_file(file).map_err(zip_error)?,
        }
        parts.insert(name);
    }
    for (part, replacement) in changes {
        if parts.contains(part) || dropped.contains(part.as_str()) {
            continue;
        }
        output
            .start_file(part.as_str(), zip::write::SimpleFileOptions::default())
            .map_err(zip_error)?;
        output.write_all(replacement)?;
        parts.insert(part.clone());
        changed.insert(part.clone());
    }
    let removed = removals.iter().filter(|part| removed.contains(*part)).cloned().collect();
    Ok((
        output.finish().map_err(zip_error)?.into_inner(),
        ArchiveRewrite { parts, changed, removed },
    ))
}

fn write_archive_parts(parts: &BTreeMap<String, Vec<u8>>) -> Result<Vec<u8>, ConvertError> {
    let mut output = zip::ZipWriter::new(Cursor::new(Vec::new()));
    for (part, bytes) in parts {
        output.start_file(part, zip::write::SimpleFileOptions::default()).map_err(zip_error)?;
        output.write_all(bytes)?;
    }
    Ok(output.finish().map_err(zip_error)?.into_inner())
}

fn zip_error(error: zip::result::ZipError) -> ConvertError {
    ConvertError::malformed(format!("cannot write PPTX archive: {error}"))
}

fn xml_error(error: quick_xml::Error) -> ConvertError {
    ConvertError::malformed(format!("cannot write PPTX XML: {error}"))
}

#[cfg(test)]
mod tests {
    use super::*;

    fn fixture() -> Vec<u8> {
        let parts = [
            ("[Content_Types].xml", br#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/></Types>"#.as_slice()),
            ("ppt/presentation.xml", br#"<p:presentation xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><p:sldIdLst><p:sldId id="407" r:id="rId7"/></p:sldIdLst></p:presentation>"#.as_slice()),
            ("ppt/_rels/presentation.xml.rels", br#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId7" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide1.xml"/></Relationships>"#.as_slice()),
            ("ppt/slides/slide1.xml", br#"<p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><p:cSld><p:spTree><p:sp><p:nvSpPr><p:cNvPr id="12" name="Body"/></p:nvSpPr><p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="100" cy="200"/></a:xfrm></p:spPr><p:txBody><a:bodyPr><a:noAutofit/></a:bodyPr><a:lstStyle/><a:p><a:pPr lvl="1"><a:defRPr spc="40"/></a:pPr><a:r><a:rPr b="1" spc="20"/><a:t>first</a:t></a:r><a:r><a:rPr i="1"/><a:t>second</a:t></a:r><a:endParaRPr lang="en-US"/></a:p></p:txBody></p:sp><p:pic><p:nvPicPr><p:cNvPr id="13" name="Picture"/></p:nvPicPr><p:blipFill><a:blip r:embed="rId2"/></p:blipFill></p:pic></p:spTree></p:cSld></p:sld>"#.as_slice()),
            ("ppt/slides/_rels/slide1.xml.rels", br#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/image1.png"/><Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesSlide" Target="../notesSlides/notesSlide1.xml"/></Relationships>"#.as_slice()),
            ("ppt/notesSlides/notesSlide1.xml", br#"<p:notes xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><p:cSld><p:spTree><p:sp><p:nvSpPr><p:cNvPr id="21" name="Notes"/><p:nvPr><p:ph type="body"/></p:nvPr></p:nvSpPr><p:txBody><a:bodyPr/><a:p><a:r><a:t>old notes</a:t></a:r></a:p></p:txBody></p:sp></p:spTree></p:cSld></p:notes>"#.as_slice()),
            ("ppt/notesSlides/_rels/notesSlide1.xml.rels", br#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"/>"#.as_slice()),
            ("ppt/media/image1.png", b"old-image".as_slice()),
            ("ppt/theme/theme1.xml", b"theme-exact".as_slice()),
            ("custom/unknown.bin", b"unknown-exact".as_slice()),
        ];
        let mut writer = zip::ZipWriter::new(Cursor::new(Vec::new()));
        for (name, bytes) in parts {
            writer.start_file(name, zip::write::SimpleFileOptions::default()).unwrap();
            writer.write_all(bytes).unwrap();
        }
        writer.finish().unwrap().into_inner()
    }

    /// Commit a change set the way every edit does, for building test packages.
    fn with_changes_result(
        bytes: &[u8],
        changes: &BTreeMap<String, Vec<u8>>,
    ) -> Result<Vec<u8>, ConvertError> {
        Ok(rewrite_archive_raw(bytes, changes, &[])?.0)
    }

    fn with_changes(bytes: &[u8], changes: &BTreeMap<String, Vec<u8>>) -> Vec<u8> {
        with_changes_result(bytes, changes).unwrap()
    }

    fn paragraph(bytes: &[u8]) -> SourceLocator {
        to_document_with_source(bytes, Format::Pptx)
            .unwrap()
            .source
            .nodes
            .into_iter()
            .find(|node| node.locator.kind == SourceNodeKind::Paragraph)
            .unwrap()
            .locator
    }

    fn locator(bytes: &[u8], kind: SourceNodeKind) -> SourceLocator {
        to_document_with_source(bytes, Format::Pptx)
            .unwrap()
            .source
            .nodes
            .into_iter()
            .find(|node| node.locator.kind == kind)
            .unwrap()
            .locator
    }

    fn with_slide(bytes: &[u8], slide: &str) -> Vec<u8> {
        with_changes(
            bytes,
            &BTreeMap::from([("ppt/slides/slide1.xml".into(), slide.as_bytes().to_vec())]),
        )
    }

    #[test]
    fn no_op_is_byte_identical() {
        let bytes = fixture();
        let (output, ledger) = pptx_noop(&bytes).unwrap();
        assert_eq!(output, bytes);
        assert!(ledger.is_byte_identical());
    }

    #[test]
    fn canonical_paragraph_edit_preserves_run_properties_and_unrelated_parts() {
        let bytes = fixture();
        let (output, ledger) = pptx_replace_paragraph_text(
            &bytes,
            &paragraph(&bytes),
            "[g1]SECOND[/g1][g0]FIRST[/g0]",
        )
        .unwrap();
        assert_eq!(ledger.entries.iter().filter(|entry| !entry.byte_identical).count(), 1);
        let parts = archive_parts(&output).unwrap();
        assert_eq!(parts["ppt/theme/theme1.xml"], b"theme-exact");
        assert_eq!(parts["custom/unknown.bin"], b"unknown-exact");
        assert_eq!(
            parts["ppt/slides/_rels/slide1.xml.rels"],
            archive_parts(&bytes).unwrap()["ppt/slides/_rels/slide1.xml.rels"]
        );
        let slide = std::str::from_utf8(&parts["ppt/slides/slide1.xml"]).unwrap();
        assert!(slide.contains("<a:rPr i=\"1\"/><a:t>SECOND</a:t>"));
        assert!(slide.contains("<a:rPr b=\"1\" spc=\"20\"/><a:t>FIRST</a:t>"));
        assert!(slide.contains("<a:pPr lvl=\"1\"><a:defRPr spc=\"40\"/></a:pPr>"));
        assert!(slide.contains("<a:endParaRPr lang=\"en-US\"/>"));
        to_document_with_source(&output, Format::Pptx).unwrap();
    }

    #[test]
    fn invalid_markers_are_refused_without_output() {
        let bytes = fixture();
        assert!(matches!(
            pptx_replace_paragraph_text(&bytes, &paragraph(&bytes), "[g0]only[/g0]"),
            Err(ConvertError::Unsupported(_))
        ));
    }

    #[test]
    fn text_level_visibility_fonts_autofit_geometry_and_spacing_reopen() {
        let bytes = fixture();
        let body = locator(&bytes, SourceNodeKind::TextBody);
        assert!(
            shape_range(
                std::str::from_utf8(&archive_parts(&bytes).unwrap()["ppt/slides/slide1.xml"])
                    .unwrap(),
                &body
            )
            .is_ok(),
            "{:?}",
            body
        );
        let (bytes, _) = pptx_replace_text(&bytes, &body, &["one".into(), "two".into()]).unwrap();
        let paragraph = paragraph(&bytes);
        let (bytes, _) = pptx_set_paragraph_level(&bytes, &paragraph, 4).unwrap();
        let body = locator(&bytes, SourceNodeKind::TextBody);
        let (bytes, _) = pptx_set_fonts(&bytes, &body, Some("Aptos"), Some("Yu Gothic")).unwrap();
        let body = locator(&bytes, SourceNodeKind::TextBody);
        let (bytes, _) = pptx_set_text_autofit(&bytes, &body).unwrap();
        let body = locator(&bytes, SourceNodeKind::TextBody);
        let (bytes, _) = pptx_expand_shape_geometry(&bytes, &body, 50.0).unwrap();
        let body = locator(&bytes, SourceNodeKind::TextBody);
        let (bytes, _) = pptx_clear_character_spacing(&bytes, &body).unwrap();
        let body = locator(&bytes, SourceNodeKind::TextBody);
        let (bytes, _) = pptx_set_shape_hidden(&bytes, &body, true).unwrap();
        let slide = locator(&bytes, SourceNodeKind::Slide);
        let (bytes, _) = pptx_set_slide_hidden(&bytes, &slide, true).unwrap();
        let parts = archive_parts(&bytes).unwrap();
        let xml = std::str::from_utf8(&parts["ppt/slides/slide1.xml"]).unwrap();
        assert!(xml.contains("lvl=\"4\""));
        assert!(xml.contains("typeface=\"Aptos\""));
        assert!(xml.contains("typeface=\"Yu Gothic\""));
        assert!(xml.contains("<a:normAutofit/>"));
        assert!(xml.contains("cx=\"150\" cy=\"300\""));
        assert!(!xml.contains("spc=\"20\""));
        assert!(xml.contains("id=\"12\" name=\"Body\" hidden=\"1\""));
        assert!(xml.contains("<p:sld") && xml.contains(" show=\"0\""));
        to_document_with_source(&bytes, Format::Pptx).unwrap();
    }

    #[test]
    fn text_autofit_expands_a_self_closing_body_properties_tag() {
        let bytes = fixture();
        let original = archive_parts(&bytes).unwrap();
        let slide = std::str::from_utf8(&original["ppt/slides/slide1.xml"])
            .unwrap()
            .replace("<a:bodyPr><a:noAutofit/></a:bodyPr>", "<a:bodyPr rtlCol=\"0\"/>");
        let bytes = with_slide(&bytes, &slide);
        let body = locator(&bytes, SourceNodeKind::TextBody);
        let (output, _) = pptx_set_text_autofit(&bytes, &body).unwrap();
        let parts = archive_parts(&output).unwrap();
        let xml = std::str::from_utf8(&parts["ppt/slides/slide1.xml"]).unwrap();
        assert!(xml.contains("<a:bodyPr rtlCol=\"0\"><a:normAutofit/></a:bodyPr>"));
        to_document_with_source(&output, Format::Pptx).unwrap();
    }

    #[test]
    fn whole_text_replacement_keeps_each_paragraphs_own_style() {
        let bytes = fixture();
        let original = archive_parts(&bytes).unwrap();
        let slide = std::str::from_utf8(&original["ppt/slides/slide1.xml"])
            .unwrap()
            .replace(
                "</a:p></p:txBody>",
                "</a:p><a:p><a:pPr lvl=\"2\"/><a:r><a:rPr sz=\"900\"/><a:t>third</a:t></a:r></a:p></p:txBody>",
            );
        let bytes = with_slide(&bytes, &slide);
        let body = locator(&bytes, SourceNodeKind::TextBody);
        let (output, _) =
            pptx_replace_text(&bytes, &body, &["heading".into(), "bullet".into()]).unwrap();
        let parts = archive_parts(&output).unwrap();
        let slide = std::str::from_utf8(&parts["ppt/slides/slide1.xml"]).unwrap();
        assert!(slide.contains("<a:pPr lvl=\"1\"><a:defRPr spc=\"40\"/></a:pPr>"));
        assert!(slide.contains("<a:pPr lvl=\"2\"/><a:r><a:rPr sz=\"900\"/><a:t>bullet</a:t>"));
    }

    #[test]
    fn level_zero_removes_the_native_level_attribute() {
        let bytes = fixture();
        let (output, _) = pptx_set_paragraph_level(&bytes, &paragraph(&bytes), 0).unwrap();
        let parts = archive_parts(&output).unwrap();
        let slide = std::str::from_utf8(&parts["ppt/slides/slide1.xml"]).unwrap();
        assert!(slide.contains("<a:pPr><a:defRPr spc=\"40\"/></a:pPr>"));
        assert!(!slide.contains("lvl=\"0\""));
    }

    #[test]
    fn field_children_are_preserved_but_are_not_translation_runs() {
        let bytes = fixture();
        let original = archive_parts(&bytes).unwrap();
        let slide = std::str::from_utf8(&original["ppt/slides/slide1.xml"])
            .unwrap()
            .replace(
                "<a:r><a:rPr i=\"1\"/><a:t>second</a:t></a:r>",
                "<a:fld id=\"{field}\" type=\"slidenum\"><a:rPr/><a:t>1</a:t></a:fld><a:r><a:rPr i=\"1\"/><a:t>second</a:t></a:r>",
            );
        let bytes = with_slide(&bytes, &slide);
        let parsed = to_document_with_source(&bytes, Format::Pptx).unwrap();
        let runs: Vec<_> = parsed
            .source
            .nodes
            .iter()
            .filter(|node| node.locator.kind == SourceNodeKind::Run)
            .collect();
        assert_eq!(runs.len(), 3, "2 slide runs and the notes run");
        let (output, _) = pptx_replace_paragraph_text(
            &bytes,
            &paragraph(&bytes),
            "[g0]FIRST[/g0][g1]SECOND[/g1]",
        )
        .unwrap();
        let parts = archive_parts(&output).unwrap();
        let slide = std::str::from_utf8(&parts["ppt/slides/slide1.xml"]).unwrap();
        assert!(
            slide.contains("<a:fld id=\"{field}\" type=\"slidenum\"><a:rPr/><a:t>1</a:t></a:fld>")
        );
        assert!(slide.contains("<a:t>FIRST</a:t>"));
        assert!(slide.contains("<a:t>SECOND</a:t>"));
    }

    #[test]
    fn table_cell_locators_edit_only_the_addressed_text_body() {
        let bytes = fixture();
        let table = r#"<p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><p:cSld><p:spTree><p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="30" name="Table"/></p:nvGraphicFramePr><a:graphic><a:graphicData><a:tbl><a:tr><a:tc><a:txBody><a:bodyPr/><a:p><a:r><a:rPr b="1"/><a:t>first cell</a:t></a:r></a:p></a:txBody></a:tc><a:tc><a:txBody><a:p><a:r><a:rPr i="1"/><a:t>second cell</a:t></a:r></a:p></a:txBody></a:tc></a:tr></a:tbl></a:graphicData></a:graphic></p:graphicFrame></p:spTree></p:cSld></p:sld>"#;
        let bytes = with_slide(&bytes, table);
        let parsed = to_document_with_source(&bytes, Format::Pptx).unwrap();
        let bodies: Vec<_> = parsed
            .source
            .nodes
            .iter()
            .filter(|node| {
                node.locator.kind == SourceNodeKind::TextBody
                    && node.locator.part == "ppt/slides/slide1.xml"
            })
            .map(|node| node.locator.clone())
            .collect();
        let paragraphs: Vec<_> = parsed
            .source
            .nodes
            .iter()
            .filter(|node| {
                node.locator.kind == SourceNodeKind::Paragraph
                    && node.locator.part == "ppt/slides/slide1.xml"
            })
            .map(|node| node.locator.clone())
            .collect();
        assert_eq!(bodies.len(), 2);
        assert_eq!(paragraphs.len(), 2);

        let (bytes, _) = pptx_replace_text(&bytes, &bodies[1], &["whole cell".into()]).unwrap();
        let reparsed = to_document_with_source(&bytes, Format::Pptx).unwrap();
        let second_paragraph = reparsed
            .source
            .nodes
            .iter()
            .filter(|node| {
                node.locator.kind == SourceNodeKind::Paragraph
                    && node.locator.part == "ppt/slides/slide1.xml"
            })
            .nth(1)
            .unwrap()
            .locator
            .clone();
        let (bytes, _) = pptx_replace_paragraph_text(&bytes, &second_paragraph, "changed").unwrap();
        let (bytes, _) = pptx_set_fonts(&bytes, &bodies[1], Some("Aptos"), None).unwrap();
        let (bytes, _) = pptx_set_text_autofit(&bytes, &bodies[1]).unwrap();
        let parts = archive_parts(&bytes).unwrap();
        let slide = std::str::from_utf8(&parts["ppt/slides/slide1.xml"]).unwrap();
        assert!(slide.contains("<a:t>first cell</a:t>"));
        assert!(
            slide
                .contains("<a:rPr i=\"1\"><a:latin typeface=\"Aptos\"/></a:rPr><a:t>changed</a:t>")
        );
        assert_eq!(slide.matches("<a:normAutofit/>").count(), 1);
        to_document_with_source(&bytes, Format::Pptx).unwrap();
    }

    #[test]
    fn image_and_notes_edits_use_reader_relationship_evidence() {
        let bytes = fixture();
        let image = locator(&bytes, SourceNodeKind::Image);
        let (bytes, _) = pptx_replace_image(&bytes, &image, b"new-image").unwrap();
        let notes = locator(&bytes, SourceNodeKind::Notes);
        let (bytes, _) = pptx_set_notes(&bytes, &notes, &["new notes".into()]).unwrap();
        let parts = archive_parts(&bytes).unwrap();
        assert_eq!(parts["ppt/media/image1.png"], b"new-image");
        assert!(
            std::str::from_utf8(&parts["ppt/notesSlides/notesSlide1.xml"])
                .unwrap()
                .contains("new notes")
        );
        assert_eq!(parts["custom/unknown.bin"], b"unknown-exact");
        to_document_with_source(&bytes, Format::Pptx).unwrap();
    }

    #[test]
    fn slide_duplication_preserves_source_and_removes_notes_relationship() {
        let bytes = fixture();
        let slide = locator(&bytes, SourceNodeKind::Slide);
        let (output, _) = pptx_duplicate_slide(&bytes, &slide, "408", 2).unwrap();
        let parts = archive_parts(&output).unwrap();
        assert_eq!(parts["ppt/slides/slide2.xml"], parts["ppt/slides/slide1.xml"]);
        let rels = std::str::from_utf8(&parts["ppt/slides/_rels/slide2.xml.rels"]).unwrap();
        assert!(!rels.contains(NOTES_REL));
        assert!(rels.contains("relationships/image"));
        assert!(
            std::str::from_utf8(&parts["ppt/presentation.xml"]).unwrap().contains("id=\"408\"")
        );
        to_document_with_source(&output, Format::Pptx).unwrap();
    }

    #[test]
    fn slide_reorder_and_removal_update_the_package_lists() {
        let bytes = fixture();
        let slide = locator(&bytes, SourceNodeKind::Slide);
        let (bytes, _) = pptx_duplicate_slide(&bytes, &slide, "408", 2).unwrap();
        let (bytes, _) = pptx_reorder_slide(&bytes, 2, 1).unwrap();
        let parts = archive_parts(&bytes).unwrap();
        let presentation = std::str::from_utf8(&parts["ppt/presentation.xml"]).unwrap();
        assert!(
            presentation.find("id=\"408\"").unwrap() < presentation.find("id=\"407\"").unwrap()
        );

        let parsed = to_document_with_source(&bytes, Format::Pptx).unwrap();
        let first = parsed
            .source
            .nodes
            .iter()
            .find(|node| node.locator.kind == SourceNodeKind::Slide)
            .unwrap()
            .locator
            .clone();
        assert_eq!(first.part, "ppt/slides/slide2.xml");
        let (bytes, _) = pptx_remove_slide(&bytes, &first).unwrap();
        let parts = archive_parts(&bytes).unwrap();
        assert!(!parts.contains_key("ppt/slides/slide2.xml"));
        assert!(!parts.contains_key("ppt/slides/_rels/slide2.xml.rels"));
        assert!(
            !std::str::from_utf8(&parts["ppt/presentation.xml"]).unwrap().contains("id=\"408\"")
        );
        to_document_with_source(&bytes, Format::Pptx).unwrap();
    }

    #[test]
    fn revision_tracking_cleanup_removes_only_declared_revision_parts() {
        let bytes = fixture();
        let parts = archive_parts(&bytes).unwrap();
        let rels = text_part(&parts, "ppt/_rels/presentation.xml.rels").unwrap();
        let rel = r#"<Relationship Id="rId99" Type="http://schemas.microsoft.com/office/2018/10/relationships/revisionInfo" Target="revisionInfo/revisionInfo1.xml"/>"#;
        let rels = insert_before_end(rels, "Relationships", rel).unwrap();
        let types = text_part(&parts, "[Content_Types].xml").unwrap();
        let types = insert_before_end(types, "Types", r#"<Override PartName="/ppt/revisionInfo/revisionInfo1.xml" ContentType="application/xml"/>"#).unwrap();
        let bytes = with_changes_result(
            &bytes,
            &BTreeMap::from([
                ("ppt/_rels/presentation.xml.rels".into(), rels.into_bytes()),
                ("[Content_Types].xml".into(), types.into_bytes()),
                ("ppt/revisionInfo/revisionInfo1.xml".into(), b"<revision/>".to_vec()),
            ]),
        )
        .unwrap();
        let (cleaned, _) = pptx_strip_revision_tracking(&bytes).unwrap();
        let parts = archive_parts(&cleaned).unwrap();
        assert!(!parts.contains_key("ppt/revisionInfo/revisionInfo1.xml"));
        assert_eq!(parts["custom/unknown.bin"], b"unknown-exact");
        assert!(
            !std::str::from_utf8(&parts["ppt/_rels/presentation.xml.rels"])
                .unwrap()
                .contains("revisionInfo")
        );
        to_document_with_source(&cleaned, Format::Pptx).unwrap();
    }

    #[test]
    fn cross_package_import_copies_notes_and_deduplicates_media() {
        let target = fixture();
        let source = fixture();
        let slide = locator(&source, SourceNodeKind::Slide);
        let (output, _) = pptx_import_slide(&target, &source, &slide).unwrap();
        let parts = archive_parts(&output).unwrap();
        assert!(parts.contains_key("ppt/slides/slide2.xml"));
        assert!(parts.contains_key("ppt/notesSlides/notesSlide2.xml"));
        assert!(!parts.contains_key("ppt/media/image2.png"));
        let rels = std::str::from_utf8(&parts["ppt/slides/_rels/slide2.xml.rels"]).unwrap();
        assert!(rels.contains("../media/image1.png"));
        assert!(rels.contains("../notesSlides/notesSlide2.xml"));
        let parsed = to_document_with_source(&output, Format::Pptx).unwrap();
        assert_eq!(
            parsed
                .source
                .nodes
                .iter()
                .filter(|node| node.locator.kind == SourceNodeKind::Slide)
                .count(),
            2
        );
    }

    #[test]
    fn package_normalization_compacts_sparse_slide_part_names() {
        let bytes = fixture();
        let slide = locator(&bytes, SourceNodeKind::Slide);
        let (bytes, _) = pptx_duplicate_slide(&bytes, &slide, "500", 5).unwrap();
        let (output, _) = pptx_compact_slide_part_names(&bytes).unwrap();
        let parts = archive_parts(&output).unwrap();
        assert!(parts.contains_key("ppt/slides/slide2.xml"));
        assert!(!parts.contains_key("ppt/slides/slide5.xml"));
        assert!(
            std::str::from_utf8(&parts["ppt/_rels/presentation.xml.rels"])
                .unwrap()
                .contains("Target=\"slides/slide2.xml\"")
        );
        to_document_with_source(&output, Format::Pptx).unwrap();
    }

    #[test]
    fn edits_refuse_wrong_or_stale_locators_and_unsafe_inputs() {
        let bytes = fixture();
        let slide = locator(&bytes, SourceNodeKind::Slide);
        assert!(pptx_set_fonts(&bytes, &slide, Some("Aptos"), None).is_err());
        let mut body = locator(&bytes, SourceNodeKind::TextBody);
        body.native_id = Some("missing".into());
        assert!(pptx_set_text_autofit(&bytes, &body).is_err());
        let body = locator(&bytes, SourceNodeKind::TextBody);
        assert!(pptx_expand_shape_geometry(&bytes, &body, 0.0).is_err());
        assert!(pptx_set_fonts(&bytes, &body, None, None).is_err());
        assert!(pptx_duplicate_slide(&bytes, &slide, "408", 1).is_err());
    }

    #[test]
    fn exact_geometry_and_shape_deletion_use_native_shape_identity() {
        let bytes = fixture();
        let body = locator(&bytes, SourceNodeKind::TextBody);
        let (resized, _) = pptx_set_shape_geometry(&bytes, &body, 10, 20, 300, 400).unwrap();
        let parts = archive_parts(&resized).unwrap();
        let slide = std::str::from_utf8(&parts["ppt/slides/slide1.xml"]).unwrap();
        assert!(slide.contains("<a:off x=\"10\" y=\"20\""));
        assert!(slide.contains("<a:ext cx=\"300\" cy=\"400\""));

        let (deleted, _) = pptx_delete_shape(&resized, &body).unwrap();
        let parsed = to_document_with_source(&deleted, Format::Pptx).unwrap();
        assert!(!parsed.source.nodes.iter().any(|node| {
            node.locator.kind == SourceNodeKind::Shape && node.locator.native_id == body.native_id
        }));
    }

    #[test]
    fn chart_text_has_native_addresses_and_targeted_cache_writes() {
        let bytes = with_changes_result(&fixture(), &BTreeMap::from([(
            "ppt/charts/chart1.xml".into(),
            br#"<?xml version="1.0"?><c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><c:chart><c:title><c:tx><c:rich><a:p><a:r><a:t>Revenue</a:t></a:r></a:p></c:rich></c:tx></c:title><c:plotArea><c:barChart><c:ser><c:tx><c:strRef><c:strCache><c:pt idx="0"><c:v>North</c:v></c:pt></c:strCache></c:strRef></c:tx><c:cat><c:strRef><c:strCache><c:pt idx="0"><c:v>Q1</c:v></c:pt></c:strCache></c:strRef></c:cat></c:ser></c:barChart></c:plotArea></c:chart></c:chartSpace>"#.to_vec(),
        )])).unwrap();
        let strings = pptx_chart_text(&bytes).unwrap();
        assert_eq!(
            strings.iter().map(|v| v.value.as_str()).collect::<Vec<_>>(),
            ["Revenue", "North", "Q1"]
        );
        let (changed, ledger) =
            pptx_replace_chart_text(&bytes, &strings[2].locator, "Quarter & One").unwrap();
        let after = pptx_chart_text(&changed).unwrap();
        assert_eq!(after[2].value, "Quarter & One");
        assert_eq!(after[0].value, "Revenue");
        assert_eq!(after[1].value, "North");
        assert_eq!(
            ledger
                .entries
                .iter()
                .filter(|v| !v.byte_identical)
                .map(|v| v.part.as_str())
                .collect::<Vec<_>>(),
            ["ppt/charts/chart1.xml"]
        );
    }

    #[test]
    fn fill_chart_updates_cache_and_keeps_type_and_style() {
        let bytes = with_changes_result(&fixture(), &BTreeMap::from([
            (
                "ppt/slides/slide1.xml".into(),
                br#"<p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"><p:cSld><p:spTree><p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="40" name="Conversion factors"/></p:nvGraphicFramePr><a:graphic><a:graphicData><c:chart r:id="rId9"/></a:graphicData></a:graphic></p:graphicFrame></p:spTree></p:cSld></p:sld>"#.to_vec(),
            ),
            (
                "ppt/slides/_rels/slide1.xml.rels".into(),
                br#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId9" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart" Target="../charts/chart1.xml"/></Relationships>"#.to_vec(),
            ),
            (
                "ppt/charts/chart1.xml".into(),
                br#"<?xml version="1.0"?><c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:style val="2"/><c:chart><c:plotArea><c:barChart><c:barDir val="bar"/><c:ser><c:tx><c:strRef><c:f>Sheet1!$B$1</c:f><c:strCache><c:ptCount val="1"/><c:pt idx="0"><c:v>Old</c:v></c:pt></c:strCache></c:strRef></c:tx><c:spPr/><c:cat><c:strRef><c:f>Sheet1!$A$2:$A$4</c:f><c:strCache><c:ptCount val="3"/><c:pt idx="0"><c:v>A</c:v></c:pt><c:pt idx="1"><c:v>B</c:v></c:pt><c:pt idx="2"><c:v>C</c:v></c:pt></c:strCache></c:strRef></c:cat><c:val><c:numRef><c:f>Sheet1!$B$2:$B$4</c:f><c:numCache><c:formatCode>General</c:formatCode><c:ptCount val="3"/><c:pt idx="0"><c:v>1</c:v></c:pt><c:pt idx="1"><c:v>2</c:v></c:pt><c:pt idx="2"><c:v>3</c:v></c:pt></c:numCache></c:numRef></c:val></c:ser></c:barChart></c:plotArea></c:chart></c:chartSpace>"#.to_vec(),
            ),
        ])).unwrap();
        let chart = locator(&bytes, SourceNodeKind::Chart);
        assert_eq!(chart.part, "ppt/charts/chart1.xml");
        let (changed, ledger) = pptx_fill_chart(
            &bytes,
            &chart,
            &["Design".into(), "Screen".into()],
            &[PptxChartSeriesFill { name: "Q4".into(), values: vec![23.5, 16.9] }],
        )
        .unwrap();
        let parts = archive_parts(&changed).unwrap();
        let xml = std::str::from_utf8(&parts["ppt/charts/chart1.xml"]).unwrap();
        assert!(xml.contains("<c:barChart>"));
        assert!(xml.contains("<c:style val=\"2\"/>"));
        assert!(xml.contains("<c:v>Design</c:v>"));
        assert!(xml.contains("<c:v>Screen</c:v>"));
        assert!(xml.contains("<c:v>Q4</c:v>"));
        assert!(xml.contains("<c:v>23.5</c:v>"));
        assert!(xml.contains("<c:spPr/>"));
        assert_eq!(chart_type_of(xml), Some("barChart"));
        assert_eq!(
            ledger
                .entries
                .iter()
                .filter(|entry| !entry.byte_identical)
                .map(|entry| entry.part.as_str())
                .collect::<Vec<_>>(),
            ["ppt/charts/chart1.xml"]
        );
        assert!(
            pptx_fill_chart(
                &bytes,
                &chart,
                &["A".into(), "B".into(), "C".into(), "D".into()],
                &[PptxChartSeriesFill { name: "Q4".into(), values: vec![1.0, 2.0, 3.0, 4.0] }],
            )
            .is_err()
        );
    }
}
