//! Conservative DOCX package preservation and native-locator edits.

use crate::error::ConvertError;
use crate::model::{SourceLocator, SourceNodeKind};
use quick_xml::events::{BytesEnd, BytesStart, BytesText, Event};
use quick_xml::{Reader, Writer};
use std::io::{Cursor, Write};
use std::ops::Range;

/// Parse a canonical marked paragraph into output-order run pieces.
pub(crate) fn parse_canonical_runs(
    marked: &str,
    run_count: usize,
) -> Result<Vec<(usize, String)>, ConvertError> {
    if run_count <= 1 || (!marked.contains("[g") && !marked.contains("[/g")) {
        return Ok(vec![(0, marked.to_string())]);
    }
    let mut seen = vec![false; run_count];
    let mut pieces = Vec::new();
    let mut cursor = 0usize;
    while cursor < marked.len() {
        let remainder = &marked[cursor..];
        if !remainder.starts_with("[g") {
            let next = remainder.find("[g").unwrap_or(remainder.len());
            let loose = &remainder[..next];
            if !loose.trim().is_empty() {
                return Err(marker_error("text outside an owned run marker"));
            }
            if !loose.is_empty() {
                pieces.push((0, loose.to_string()));
            }
            cursor += next;
            continue;
        }
        let open_tail = &remainder[2..];
        let digits = open_tail.bytes().take_while(u8::is_ascii_digit).count();
        if digits == 0 || open_tail.as_bytes().get(digits) != Some(&b']') {
            return Err(marker_error("malformed opening marker"));
        }
        let index: usize =
            open_tail[..digits].parse().map_err(|_| marker_error("run marker index is invalid"))?;
        if index >= run_count {
            return Err(marker_error("run marker is not owned by this paragraph"));
        }
        if seen[index] {
            return Err(marker_error("run marker is duplicated"));
        }
        cursor += 2 + digits + 1;
        let closing = format!("[/g{index}]");
        let remainder = &marked[cursor..];
        let Some(close_offset) = remainder.find(&closing) else {
            return Err(marker_error("run marker is unbalanced"));
        };
        let content = &remainder[..close_offset];
        if content.contains("[g") || content.contains("[/g") {
            return Err(marker_error("run markers are nested or crossed"));
        }
        seen[index] = true;
        pieces.push((index, content.to_string()));
        cursor += close_offset + closing.len();
    }
    if seen.iter().any(|seen| !seen) {
        return Err(marker_error("one or more owned run markers are missing"));
    }
    let mut merged: Vec<(usize, String)> = Vec::new();
    for piece in pieces {
        if let Some(last) = merged.last_mut()
            && last.0 == piece.0
        {
            last.1.push_str(&piece.1);
        } else {
            merged.push(piece);
        }
    }
    Ok(merged)
}

fn marker_error(detail: &str) -> ConvertError {
    ConvertError::Unsupported(format!("invalid canonical run markers: {detail}"))
}

/// Validate a DOCX and return its original package bytes unchanged.
pub(super) fn no_op(bytes: &[u8]) -> Result<Vec<u8>, ConvertError> {
    super::parse(bytes)?;
    Ok(bytes.to_vec())
}

/// Replace the text in one simple DOCX run selected by reader evidence.
///
/// This first writer slice refuses complex runs. A supported run contains
/// exactly one `w:t` and no tabs, breaks, fields, drawings or objects. That
/// keeps every unrelated element and package part intact without guessing how
/// a replacement should interact with mixed run content.
pub(super) fn replace_run_text(
    bytes: &[u8],
    locator: &SourceLocator,
    replacement: &str,
) -> Result<Vec<u8>, ConvertError> {
    validate_run_locator(locator)?;
    let target_paragraph = locator.path[0];
    let target_run = locator.path[1];

    let mut archive = zip::ZipArchive::new(Cursor::new(bytes))
        .map_err(|e| ConvertError::malformed(format!("not a readable zip archive: {e}")))?;
    let part_bytes = {
        let mut part = archive
            .by_name(&locator.part)
            .map_err(|_| ConvertError::MissingPart { part: locator.part.clone() })?;
        let mut part_bytes = Vec::new();
        std::io::Read::read_to_end(&mut part, &mut part_bytes).map_err(|e| {
            ConvertError::Malformed {
                part: Some(locator.part.clone()),
                detail: format!("unreadable archive entry: {e}"),
            }
        })?;
        part_bytes
    };

    inspect_target_run(&part_bytes, target_paragraph, target_run, &locator.part)?;
    let edited_part =
        rewrite_target_run(&part_bytes, target_paragraph, target_run, replacement, &locator.part)?;

    let mut output = zip::ZipWriter::new(Cursor::new(Vec::new()));
    for index in 0..archive.len() {
        let file = archive.by_index(index).map_err(|e| ConvertError::Malformed {
            part: None,
            detail: format!("unreadable archive entry {index}: {e}"),
        })?;
        if file.name() == locator.part {
            let options = zip::write::SimpleFileOptions::default()
                .compression_method(file.compression())
                .last_modified_time(file.last_modified().unwrap_or_default());
            output.start_file(locator.part.clone(), options).map_err(zip_error)?;
            output.write_all(&edited_part)?;
        } else {
            output.raw_copy_file(file).map_err(zip_error)?;
        }
    }
    output.finish().map_err(zip_error).map(|cursor| cursor.into_inner())
}

/// Replace one paragraph's direct runs using Glinda's canonical marker rule.
pub(super) fn replace_paragraph_marked(
    bytes: &[u8],
    locator: &SourceLocator,
    marked: &str,
) -> Result<Vec<u8>, ConvertError> {
    if locator.format != "docx"
        || locator.kind != SourceNodeKind::Paragraph
        || locator.path.len() != 1
        || locator.part.is_empty()
    {
        return Err(ConvertError::Unsupported(
            "marked replacement requires a DOCX paragraph locator".into(),
        ));
    }
    let part_bytes = read_zip_part(bytes, &locator.part)?;
    let edited_part =
        rewrite_marked_paragraph(&part_bytes, locator.path[0], marked, &locator.part)?;
    let edited = replace_zip_part(bytes, &locator.part, &edited_part)?;
    super::parse(&edited)?;
    Ok(edited)
}

/// Replace one exact stretch of paragraph text and record the change in native
/// WordprocessingML revision markup.
pub(super) fn track_paragraph_replacement(
    bytes: &[u8],
    locator: &SourceLocator,
    original: &str,
    replacement: &str,
    author: &str,
    date: &str,
) -> Result<Vec<u8>, ConvertError> {
    validate_paragraph_locator(locator)?;
    if original.is_empty() {
        return Err(ConvertError::Unsupported("tracked replacement text cannot be empty".into()));
    }
    if author.trim().is_empty() {
        return Err(ConvertError::Unsupported("tracked replacement author cannot be empty".into()));
    }
    if date.trim().is_empty() {
        return Err(ConvertError::Unsupported("tracked replacement date cannot be empty".into()));
    }

    let edited = track_replacement_package(bytes, locator, original, replacement, author, date)?;
    super::parse(&edited)?;
    Ok(edited)
}

/// Accept every native insertion and deletion in all WordprocessingML story
/// parts. Untouched archive entries are copied byte-for-byte.
pub(super) fn accept_all_tracked_changes(bytes: &[u8]) -> Result<Vec<u8>, ConvertError> {
    resolve_all_tracked_changes(bytes, true)
}

/// Reject every native insertion and deletion in all WordprocessingML story
/// parts. Untouched archive entries are copied byte-for-byte.
pub(super) fn reject_all_tracked_changes(bytes: &[u8]) -> Result<Vec<u8>, ConvertError> {
    resolve_all_tracked_changes(bytes, false)
}

#[allow(clippy::too_many_arguments)]
fn track_replacement_package(
    bytes: &[u8],
    locator: &SourceLocator,
    original: &str,
    replacement: &str,
    author: &str,
    date: &str,
) -> Result<Vec<u8>, ConvertError> {
    const SETTINGS: &str = "word/settings.xml";
    const TYPES: &str = "[Content_Types].xml";
    let rels_name = crate::package::relationships::rels_part_for(&locator.part);
    let mut archive = zip::ZipArchive::new(Cursor::new(bytes))
        .map_err(|e| ConvertError::malformed(format!("not a readable zip archive: {e}")))?;
    let mut target = None;
    let mut settings = None;
    let mut rels = None;
    let mut types = None;
    let mut next_id = 0u64;
    for index in 0..archive.len() {
        let mut file = archive.by_index(index).map_err(|e| ConvertError::Malformed {
            part: None,
            detail: format!("unreadable archive entry {index}: {e}"),
        })?;
        let name = file.name().to_string();
        if name != locator.part
            && name != SETTINGS
            && name != rels_name
            && name != TYPES
            && !name.ends_with(".xml")
        {
            continue;
        }
        let mut value = Vec::new();
        std::io::Read::read_to_end(&mut file, &mut value).map_err(|e| {
            ConvertError::malformed_part(name.clone(), format!("unreadable archive entry: {e}"))
        })?;
        if name.ends_with(".xml") {
            next_id = next_id.max(next_revision_id_in_xml(&value, &name)?);
        }
        if name == locator.part {
            target = Some(value);
        } else if name == SETTINGS {
            settings = Some(value);
        } else if name == rels_name {
            rels = Some(value);
        } else if name == TYPES {
            types = Some(value);
        }
    }
    let target = target.ok_or_else(|| ConvertError::MissingPart { part: locator.part.clone() })?;
    let mut changed = std::collections::HashMap::new();
    changed.insert(
        locator.part.clone(),
        rewrite_tracked_paragraph(
            &target,
            locator.path[0],
            original,
            replacement,
            author,
            date,
            next_id,
            &locator.part,
        )?,
    );
    if let Some(settings) = settings {
        changed.insert(SETTINGS.into(), enable_track_revisions(&settings, SETTINGS)?);
    } else {
        changed.insert(SETTINGS.into(), br#"<w:settings xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:trackRevisions/></w:settings>"#.to_vec());
        let rels = rels.unwrap_or_else(|| br#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>"#.to_vec());
        changed.insert(rels_name.clone(), ensure_settings_relationship(&rels, &rels_name)?);
        let types = types.ok_or_else(|| ConvertError::MissingPart { part: TYPES.into() })?;
        changed.insert(TYPES.into(), ensure_settings_content_type(&types)?);
    }
    let mut output = zip::ZipWriter::new(Cursor::new(Vec::new()));
    let mut written = std::collections::HashSet::with_capacity(changed.len());
    for index in 0..archive.len() {
        let file = archive.by_index(index).map_err(|e| ConvertError::Malformed {
            part: None,
            detail: format!("unreadable archive entry {index}: {e}"),
        })?;
        if let Some(replacement) = changed.get(file.name()) {
            let name = file.name().to_string();
            let options = zip::write::SimpleFileOptions::default()
                .compression_method(file.compression())
                .last_modified_time(file.last_modified().unwrap_or_default());
            output.start_file(&name, options).map_err(zip_error)?;
            output.write_all(replacement)?;
            written.insert(name);
        } else {
            output.raw_copy_file(file).map_err(zip_error)?;
        }
    }
    for (name, replacement) in changed {
        if written.insert(name.clone()) {
            output.start_file(name, zip::write::SimpleFileOptions::default()).map_err(zip_error)?;
            output.write_all(&replacement)?;
        }
    }
    output.finish().map_err(zip_error).map(|cursor| cursor.into_inner())
}

fn resolve_all_tracked_changes(bytes: &[u8], accept: bool) -> Result<Vec<u8>, ConvertError> {
    let mut archive = zip::ZipArchive::new(Cursor::new(bytes))
        .map_err(|e| ConvertError::malformed(format!("not a readable zip archive: {e}")))?;
    let mut output = zip::ZipWriter::new(Cursor::new(Vec::new()));
    let mut total = 0usize;
    for index in 0..archive.len() {
        let mut file = archive.by_index(index).map_err(|e| ConvertError::Malformed {
            part: None,
            detail: format!("unreadable archive entry {index}: {e}"),
        })?;
        let name = file.name().to_string();
        if name.starts_with("word/") && name.ends_with(".xml") {
            let mut bytes = Vec::new();
            std::io::Read::read_to_end(&mut file, &mut bytes).map_err(|e| {
                ConvertError::malformed_part(name.clone(), format!("unreadable archive entry: {e}"))
            })?;
            let (changed, count) = resolve_tracked_xml(&bytes, accept, &name)?;
            total += count;
            let options = zip::write::SimpleFileOptions::default()
                .compression_method(file.compression())
                .last_modified_time(file.last_modified().unwrap_or_default());
            output.start_file(name, options).map_err(zip_error)?;
            output.write_all(&changed)?;
        } else {
            output.raw_copy_file(file).map_err(zip_error)?;
        }
    }
    if total == 0 {
        return Err(ConvertError::Unsupported(
            "the DOCX contains no tracked insertions or deletions".into(),
        ));
    }
    let edited = output.finish().map_err(zip_error)?.into_inner();
    super::parse(&edited)?;
    Ok(edited)
}

fn resolve_tracked_xml(
    bytes: &[u8],
    accept: bool,
    part: &str,
) -> Result<(Vec<u8>, usize), ConvertError> {
    let mut reader = Reader::from_reader(bytes);
    let mut writer = Writer::new(Vec::with_capacity(bytes.len()));
    let mut suppressed = 0u32;
    let mut revision_stack: Vec<bool> = Vec::new();
    let mut count = 0usize;
    loop {
        let event = reader
            .read_event()
            .map_err(|e| ConvertError::malformed_part(part, format!("invalid XML: {e}")))?;
        match event {
            Event::Start(start) if matches!(start.local_name().as_ref(), b"ins" | b"del") => {
                let local = if start.local_name().as_ref() == b"ins" { b"ins" } else { b"del" };
                count += 1;
                let keep = (local == b"ins" && accept) || (local == b"del" && !accept);
                let suppress_this = suppressed > 0 || !keep;
                if suppress_this {
                    suppressed += 1;
                }
                revision_stack.push(suppress_this);
            }
            Event::End(end) if matches!(end.local_name().as_ref(), b"ins" | b"del") => {
                let suppress_this = revision_stack.pop().ok_or_else(|| {
                    ConvertError::malformed_part(part, "tracked revision closes without opening")
                })?;
                if suppress_this {
                    suppressed -= 1;
                }
            }
            Event::Start(start) if suppressed == 0 && start.local_name().as_ref() == b"delText" => {
                writer
                    .write_event(Event::Start(copy_element_name(&start, "w:t")?))
                    .map_err(xml_error)?;
            }
            Event::End(end) if suppressed == 0 && end.local_name().as_ref() == b"delText" => {
                writer.write_event(Event::End(BytesEnd::new("w:t"))).map_err(xml_error)?;
            }
            Event::Eof => break,
            other if suppressed == 0 => {
                writer.write_event(other.into_owned()).map_err(xml_error)?
            }
            _ => {}
        }
    }
    Ok((writer.into_inner(), count))
}

fn copy_element_name(
    start: &BytesStart<'_>,
    name: &str,
) -> Result<BytesStart<'static>, ConvertError> {
    let mut output = BytesStart::new(name.to_string());
    for attribute in start.attributes() {
        output.push_attribute(
            attribute
                .map_err(|e| ConvertError::malformed(format!("invalid XML attribute: {e}")))?,
        );
    }
    Ok(output)
}

/// Delete one paragraph selected by reader evidence.
pub(super) fn delete_paragraph(
    bytes: &[u8],
    locator: &SourceLocator,
) -> Result<Vec<u8>, ConvertError> {
    validate_paragraph_locator(locator)?;
    let part_bytes = read_zip_part(bytes, &locator.part)?;
    let edited_part = remove_paragraph(&part_bytes, locator.path[0], &locator.part)?;
    let edited = replace_zip_part(bytes, &locator.part, &edited_part)?;
    super::parse(&edited)?;
    Ok(edited)
}

/// Delete an addressed heading and every following body-level block up to,
/// but not including, the next paragraph with the same heading style.
pub(super) fn delete_section(
    bytes: &[u8],
    locator: &SourceLocator,
    heading_style: &str,
) -> Result<Vec<u8>, ConvertError> {
    validate_paragraph_locator(locator)?;
    if heading_style.is_empty() {
        return Err(ConvertError::Unsupported("DOCX section heading style cannot be empty".into()));
    }
    let part_bytes = read_zip_part(bytes, &locator.part)?;
    let blocks = direct_blocks(&part_bytes, locator.path[0], &locator.part)?;
    let start = target_direct_block(&blocks)?;
    if !blocks[start].is_paragraph || blocks[start].style.as_deref() != Some(heading_style) {
        return Err(ConvertError::Unsupported(
            "DOCX section deletion requires an addressed heading with the requested style".into(),
        ));
    }
    let end = blocks
        .iter()
        .enumerate()
        .skip(start + 1)
        .find(|(_, block)| block.is_paragraph && block.style.as_deref() == Some(heading_style))
        .map_or(blocks.len(), |(index, _)| index);
    let edited_part = remove_block_range(&part_bytes, &blocks, start, end);
    let edited = replace_zip_part(bytes, &locator.part, &edited_part)?;
    super::parse(&edited)?;
    Ok(edited)
}

/// Delete an addressed body-level paragraph and following blocks until a
/// paragraph matches an end text or the requested boundary heading style.
/// The boundary paragraph is retained, matching Glinda's current writer.
pub(super) fn delete_between(
    bytes: &[u8],
    locator: &SourceLocator,
    end_texts: &[String],
    boundary_heading_style: &str,
) -> Result<Vec<u8>, ConvertError> {
    validate_paragraph_locator(locator)?;
    if boundary_heading_style.is_empty() {
        return Err(ConvertError::Unsupported(
            "DOCX boundary heading style cannot be empty".into(),
        ));
    }
    let normalized_end_texts: Vec<String> =
        end_texts.iter().map(|text| normalize_text(text)).collect();
    let part_bytes = read_zip_part(bytes, &locator.part)?;
    let blocks = direct_blocks(&part_bytes, locator.path[0], &locator.part)?;
    let start = target_direct_block(&blocks)?;
    if !blocks[start].is_paragraph {
        return Err(ConvertError::Unsupported(
            "DOCX delete-between requires a body-level paragraph locator".into(),
        ));
    }
    let end = blocks
        .iter()
        .enumerate()
        .skip(start + 1)
        .find(|(_, block)| {
            block.is_paragraph
                && (block.style.as_deref() == Some(boundary_heading_style)
                    || normalized_end_texts.contains(&normalize_text(&block.text)))
        })
        .map_or(blocks.len(), |(index, _)| index);
    let edited_part = remove_block_range(&part_bytes, &blocks, start, end);
    let edited = replace_zip_part(bytes, &locator.part, &edited_part)?;
    super::parse(&edited)?;
    Ok(edited)
}

#[derive(Debug)]
struct DirectBlock {
    range: Range<usize>,
    is_paragraph: bool,
    style: Option<String>,
    text: String,
    contains_target: bool,
    target_is_direct: bool,
}

fn direct_blocks(bytes: &[u8], target: u32, part: &str) -> Result<Vec<DirectBlock>, ConvertError> {
    let mut reader = Reader::from_reader(bytes);
    let mut depth = 0usize;
    let mut container_depth = None;
    let mut active: Option<(usize, usize)> = None;
    let mut ranges: Vec<(Range<usize>, bool, bool)> = Vec::new();
    let mut paragraph = None;
    let mut target_found = false;
    loop {
        let start_offset = reader.buffer_position() as usize;
        let event = reader
            .read_event()
            .map_err(|e| ConvertError::malformed_part(part, format!("invalid XML: {e}")))?;
        let end_offset = reader.buffer_position() as usize;
        match &event {
            Event::Start(element) => {
                let local = element.local_name();
                if container_depth.is_none()
                    && (local.as_ref() == b"body"
                        || local.as_ref() == b"hdr"
                        || local.as_ref() == b"ftr")
                {
                    container_depth = Some(depth + 1);
                } else if container_depth == Some(depth) {
                    active = Some((start_offset, ranges.len()));
                    ranges.push((start_offset..0, false, false));
                }
                if local.as_ref() == b"p" {
                    paragraph = Some(paragraph.map_or(0, |value: u32| value + 1));
                    if paragraph == Some(target) {
                        target_found = true;
                        let direct = container_depth == Some(depth);
                        if let Some((_, index)) = active {
                            ranges[index].1 = true;
                            ranges[index].2 = direct;
                        }
                    }
                }
                depth += 1;
            }
            Event::Empty(element) => {
                let direct = container_depth == Some(depth);
                let is_target = if element.local_name().as_ref() == b"p" {
                    paragraph = Some(paragraph.map_or(0, |value: u32| value + 1));
                    paragraph == Some(target)
                } else {
                    false
                };
                if is_target {
                    target_found = true;
                }
                if direct {
                    ranges.push((start_offset..end_offset, is_target, is_target));
                } else if is_target && let Some((_, index)) = active {
                    ranges[index].1 = true;
                }
            }
            Event::End(_) => {
                depth = depth.saturating_sub(1);
                if let Some((_, index)) = active
                    && container_depth == Some(depth)
                {
                    ranges[index].0.end = end_offset;
                    active = None;
                }
            }
            Event::Eof => break,
            _ => {}
        }
    }
    if !target_found {
        return Err(ConvertError::Unsupported("DOCX paragraph locator was not found".into()));
    }
    let mut output = Vec::with_capacity(ranges.len());
    for (range, contains_target, target_is_direct) in ranges {
        let fragment = bytes.get(range.clone()).ok_or_else(|| {
            ConvertError::malformed_part(part, "invalid body-level block byte range")
        })?;
        let (is_paragraph, style, text) = paragraph_facts(fragment, part)?;
        output.push(DirectBlock {
            range,
            is_paragraph,
            style,
            text,
            contains_target,
            target_is_direct,
        });
    }
    Ok(output)
}

fn paragraph_facts(
    bytes: &[u8],
    part: &str,
) -> Result<(bool, Option<String>, String), ConvertError> {
    let mut reader = Reader::from_reader(bytes);
    let mut first_element = true;
    let mut is_paragraph = false;
    let mut style = None;
    let mut text = String::new();
    let mut in_text = false;
    loop {
        let event = reader
            .read_event()
            .map_err(|e| ConvertError::malformed_part(part, format!("invalid block XML: {e}")))?;
        match event {
            Event::Start(element) => {
                if first_element {
                    is_paragraph = element.local_name().as_ref() == b"p";
                    first_element = false;
                }
                if is_paragraph && element.local_name().as_ref() == b"t" {
                    in_text = true;
                }
            }
            Event::Empty(element) => {
                if first_element {
                    is_paragraph = element.local_name().as_ref() == b"p";
                    first_element = false;
                }
                if is_paragraph && element.local_name().as_ref() == b"pStyle" {
                    style = attribute_by_local_name(&element, b"val")?;
                }
            }
            Event::Text(value) if in_text => {
                text.push_str(&value.decode().map_err(|e| {
                    ConvertError::malformed_part(part, format!("invalid paragraph text: {e}"))
                })?);
            }
            Event::End(element) if element.local_name().as_ref() == b"t" => in_text = false,
            Event::Eof => break,
            _ => {}
        }
    }
    Ok((is_paragraph, style, text))
}

fn attribute_by_local_name(
    element: &BytesStart<'_>,
    name: &[u8],
) -> Result<Option<String>, ConvertError> {
    for attribute in element.attributes() {
        let attribute = attribute
            .map_err(|e| ConvertError::malformed(format!("invalid XML attribute: {e}")))?;
        if attribute.key.local_name().as_ref() == name {
            return Ok(Some(String::from_utf8_lossy(attribute.value.as_ref()).into_owned()));
        }
    }
    Ok(None)
}

fn target_direct_block(blocks: &[DirectBlock]) -> Result<usize, ConvertError> {
    let Some((index, block)) = blocks.iter().enumerate().find(|(_, block)| block.contains_target)
    else {
        return Err(ConvertError::Unsupported("DOCX paragraph locator was not found".into()));
    };
    if !block.target_is_direct {
        return Err(ConvertError::Unsupported(
            "DOCX structural deletion requires a body-level paragraph locator".into(),
        ));
    }
    Ok(index)
}

fn remove_block_range(bytes: &[u8], blocks: &[DirectBlock], start: usize, end: usize) -> Vec<u8> {
    let start_offset = blocks[start].range.start;
    let end_offset =
        if end < blocks.len() { blocks[end].range.start } else { blocks.last().unwrap().range.end };
    let mut output = Vec::with_capacity(bytes.len() - (end_offset - start_offset));
    output.extend_from_slice(&bytes[..start_offset]);
    output.extend_from_slice(&bytes[end_offset..]);
    output
}

fn normalize_text(text: &str) -> String {
    text.split_whitespace().collect::<Vec<_>>().join(" ").to_lowercase()
}

/// Change the existing `w:ilvl` in one numbered paragraph.
pub(super) fn set_paragraph_level(
    bytes: &[u8],
    locator: &SourceLocator,
    level: u32,
) -> Result<Vec<u8>, ConvertError> {
    validate_paragraph_locator(locator)?;
    let part_bytes = read_zip_part(bytes, &locator.part)?;
    let edited_part = rewrite_paragraph_level(&part_bytes, locator.path[0], level, &locator.part)?;
    let edited = replace_zip_part(bytes, &locator.part, &edited_part)?;
    super::parse(&edited)?;
    Ok(edited)
}

/// Clone an addressed paragraph after itself, assign the requested `paraId`,
/// clear `textId`, and apply Glinda's first-text-node replacement rule.
pub(super) fn insert_paragraph_after(
    bytes: &[u8],
    locator: &SourceLocator,
    para_id: &str,
    text: &str,
) -> Result<Vec<u8>, ConvertError> {
    validate_paragraph_locator(locator)?;
    let para_id = para_id.to_ascii_uppercase();
    if para_id.len() != 8 || !para_id.bytes().all(|byte| byte.is_ascii_hexdigit()) {
        return Err(ConvertError::Unsupported(
            "new DOCX paraId must be 8 hexadecimal digits".into(),
        ));
    }
    let parsed = crate::to_document_with_source(bytes, crate::Format::Docx)?;
    if parsed.source.nodes.iter().any(|node| {
        node.locator.kind == SourceNodeKind::Paragraph
            && node.locator.part == locator.part
            && node.locator.native_id.as_deref().is_some_and(|id| id.eq_ignore_ascii_case(&para_id))
    }) {
        return Err(ConvertError::Unsupported("new DOCX paraId is already in use".into()));
    }
    let part_bytes = read_zip_part(bytes, &locator.part)?;
    let edited_part =
        insert_cloned_paragraph(&part_bytes, locator.path[0], &para_id, text, &locator.part)?;
    let edited = replace_zip_part(bytes, &locator.part, &edited_part)?;
    let reopened = crate::to_document_with_source(&edited, crate::Format::Docx)?;
    if !reopened.source.nodes.iter().any(|node| {
        node.locator.kind == SourceNodeKind::Paragraph
            && node.locator.part == locator.part
            && node.locator.native_id.as_deref() == Some(para_id.as_str())
    }) {
        return Err(ConvertError::malformed("inserted DOCX paragraph did not retain its paraId"));
    }
    Ok(edited)
}

/// Replace the media bytes behind one reader-produced DOCX image locator.
pub(super) fn replace_image(
    bytes: &[u8],
    locator: &SourceLocator,
    replacement: &[u8],
) -> Result<Vec<u8>, ConvertError> {
    if locator.format != "docx"
        || locator.kind != SourceNodeKind::Image
        || locator.part.is_empty()
        || locator.native_id.as_deref().is_none_or(str::is_empty)
    {
        return Err(ConvertError::Unsupported(
            "image replacement requires a DOCX image locator".into(),
        ));
    }
    let rel_id = locator.native_id.as_deref().unwrap();
    let rels_part = crate::package::relationships::rels_part_for(&locator.part);
    let rels = read_zip_part(bytes, &rels_part)?;
    let root = crate::package::xml::parse_xml(&rels)?;
    let relationship = root
        .child_elems()
        .find(|element| element.local == "Relationships")
        .into_iter()
        .flat_map(|element| element.child_elems())
        .find(|element| element.local == "Relationship" && element.attr_any("Id") == Some(rel_id))
        .ok_or_else(|| ConvertError::Unsupported("DOCX image relationship was not found".into()))?;
    if relationship.attr_any("TargetMode") == Some("External") {
        return Err(ConvertError::Unsupported(
            "external DOCX images have no package media to replace".into(),
        ));
    }
    let target = relationship
        .attr_any("Target")
        .ok_or_else(|| ConvertError::Unsupported("DOCX image relationship has no target".into()))?;
    let media = crate::package::path::resolve(&locator.part, target)?.path;
    let edited = replace_zip_part(bytes, &media, replacement)?;
    super::parse(&edited)?;
    Ok(edited)
}

pub(super) fn fill_table_row_cells(
    bytes: &[u8],
    locator: &SourceLocator,
    cells: &[Option<String>],
) -> Result<Vec<u8>, ConvertError> {
    validate_cell_locator(locator)?;
    let part = read_zip_part(bytes, &locator.part)?;
    let edited_part = rewrite_table(&part, locator.path[0], &locator.part, |table| {
        fill_row(table, locator.path[1], cells, &locator.part)
    })?;
    let edited = replace_zip_part(bytes, &locator.part, &edited_part)?;
    super::parse(&edited)?;
    Ok(edited)
}

pub(super) fn expand_table_row_group(
    bytes: &[u8],
    locator: &SourceLocator,
    member_rows: &[u32],
    rows: &[Vec<Option<String>>],
    para_ids: &[String],
) -> Result<Vec<u8>, ConvertError> {
    validate_cell_locator(locator)?;
    if rows.is_empty() {
        return Err(ConvertError::Unsupported("table row expansion needs at least one row".into()));
    }
    let mut members = member_rows.to_vec();
    if members.is_empty() {
        members.push(locator.path[1]);
    }
    members.sort_unstable();
    members.dedup();
    let ids = validate_fresh_para_ids(bytes, para_ids)?;
    let part = read_zip_part(bytes, &locator.part)?;
    let edited_part = rewrite_table(&part, locator.path[0], &locator.part, |table| {
        expand_rows(table, &members, rows, &ids, &locator.part)
    })?;
    let edited = replace_zip_part(bytes, &locator.part, &edited_part)?;
    super::parse(&edited)?;
    Ok(edited)
}

fn validate_cell_locator(locator: &SourceLocator) -> Result<(), ConvertError> {
    if locator.format != "docx"
        || locator.kind != SourceNodeKind::TableCell
        || locator.path.len() != 3
        || locator.part.is_empty()
    {
        return Err(ConvertError::Unsupported(
            "operation requires a DOCX table-cell locator".into(),
        ));
    }
    Ok(())
}

fn validate_fresh_para_ids(bytes: &[u8], ids: &[String]) -> Result<Vec<String>, ConvertError> {
    let ids: Vec<String> = ids.iter().map(|id| id.to_ascii_uppercase()).collect();
    if ids.iter().any(|id| id.len() != 8 || !id.bytes().all(|b| b.is_ascii_hexdigit())) {
        return Err(ConvertError::Unsupported(
            "new DOCX paraIds must be 8 hexadecimal digits".into(),
        ));
    }
    let mut unique = std::collections::HashSet::new();
    if ids.iter().any(|id| !unique.insert(id.clone())) {
        return Err(ConvertError::Unsupported("new DOCX paraIds must be unique".into()));
    }
    if package_uses_para_id(bytes, &unique)? {
        return Err(ConvertError::Unsupported("new DOCX paraId is already in use".into()));
    }
    Ok(ids)
}

/// Report whether a root element opens a WordprocessingML story.
///
/// Only stories hold `w:p` and `w:tr`, the two elements that define a
/// `w:paraId`. Styles, numbering, settings, themes, charts, diagrams and
/// properties never do, so a part is dropped at its root element instead of
/// being read to the end. The root, not the part name, decides, so a package
/// that puts its document somewhere other than `word/document.xml` is covered.
fn is_story_root(local: &[u8]) -> bool {
    matches!(
        local,
        b"document"
            | b"glossaryDocument"
            | b"hdr"
            | b"ftr"
            | b"footnotes"
            | b"endnotes"
            | b"comments"
    )
}

fn package_uses_para_id(
    bytes: &[u8],
    candidates: &std::collections::HashSet<String>,
) -> Result<bool, ConvertError> {
    if candidates.is_empty() {
        return Ok(false);
    }
    let mut archive = zip::ZipArchive::new(Cursor::new(bytes))
        .map_err(|e| ConvertError::malformed(format!("not a readable zip archive: {e}")))?;
    let mut buffer = Vec::new();
    for index in 0..archive.len() {
        let file = archive.by_index(index).map_err(|e| ConvertError::Malformed {
            part: None,
            detail: format!("unreadable archive entry {index}: {e}"),
        })?;
        if !file.name().ends_with(".xml") {
            continue;
        }
        let part = file.name().to_string();
        let mut reader = Reader::from_reader(std::io::BufReader::new(file));
        let mut root_seen = false;
        loop {
            buffer.clear();
            let event = reader
                .read_event_into(&mut buffer)
                .map_err(|e| ConvertError::malformed_part(&part, format!("invalid XML: {e}")))?;
            let start = match &event {
                Event::Start(start) | Event::Empty(start) => start,
                Event::Eof => break,
                _ => continue,
            };
            let local = start.local_name();
            if !root_seen {
                root_seen = true;
                if !is_story_root(local.as_ref()) {
                    break;
                }
                continue;
            }
            if matches!(local.as_ref(), b"p" | b"tr") && para_id_is_listed(start, candidates)? {
                return Ok(true);
            }
        }
    }
    Ok(false)
}

fn rewrite_table<F>(bytes: &[u8], target: u32, part: &str, edit: F) -> Result<Vec<u8>, ConvertError>
where
    F: FnOnce(&[u8]) -> Result<Vec<u8>, ConvertError>,
{
    let mut reader = Reader::from_reader(bytes);
    let mut table = 0u32;
    let mut target_range: Option<Range<usize>> = None;
    let mut target_depth = 0u32;
    let mut target_start = 0usize;
    loop {
        let start_offset = reader.buffer_position() as usize;
        let event = reader
            .read_event()
            .map_err(|e| ConvertError::malformed_part(part, format!("invalid XML: {e}")))?;
        let end_offset = reader.buffer_position() as usize;
        if let Event::Start(start) = &event
            && start.local_name().as_ref() == b"tbl"
        {
            let index = table;
            table += 1;
            if index == target {
                target_start = start_offset;
                target_depth = 1;
            } else if target_depth > 0 {
                target_depth += 1;
            }
        } else if target_depth > 0 && matches!(event, Event::Start(_)) {
            target_depth += 1;
        } else if target_depth > 0 && matches!(event, Event::End(_)) {
            target_depth -= 1;
            if target_depth == 0 {
                target_range = Some(target_start..end_offset);
                break;
            }
        }
        if matches!(event, Event::Eof) {
            break;
        }
    }
    let range = target_range
        .ok_or_else(|| ConvertError::Unsupported("DOCX table locator was not found".into()))?;
    let changed = edit(&bytes[range.clone()])?;
    let mut output = Vec::with_capacity(bytes.len() - range.len() + changed.len());
    output.extend_from_slice(&bytes[..range.start]);
    output.extend_from_slice(&changed);
    output.extend_from_slice(&bytes[range.end..]);
    Ok(output)
}

fn fill_row(
    table: &[u8],
    target_row: u32,
    cells: &[Option<String>],
    part: &str,
) -> Result<Vec<u8>, ConvertError> {
    rewrite_rows(table, part, |index, row| {
        if index == target_row { rewrite_row(row, cells, None, part) } else { Ok(row.to_vec()) }
    })
}

fn expand_rows(
    table: &[u8],
    members: &[u32],
    rows: &[Vec<Option<String>>],
    ids: &[String],
    part: &str,
) -> Result<Vec<u8>, ConvertError> {
    let template_index = members[0];
    let mut template: Option<Vec<u8>> = None;
    rewrite_rows(table, part, |index, row| {
        if index == template_index {
            template = Some(row.to_vec());
        }
        Ok(row.to_vec())
    })?;
    let template = template
        .ok_or_else(|| ConvertError::Unsupported("template DOCX row was not found".into()))?;
    let para_count = count_elements(&template, b"p", part)?;
    let required = para_count * rows.len();
    if ids.len() != required {
        return Err(ConvertError::Unsupported(format!(
            "table row expansion needs {required} fresh paraIds in clone source order"
        )));
    }
    let mut next_id = 0usize;
    rewrite_rows(table, part, |index, row| {
        if index == template_index {
            let mut output = Vec::new();
            for values in rows {
                let end = next_id + para_count;
                let clone = rewrite_row(row, values, Some(&ids[next_id..end]), part)?;
                output.extend_from_slice(&clone);
                next_id = end;
            }
            Ok(output)
        } else if members.binary_search(&index).is_ok() {
            Ok(Vec::new())
        } else {
            Ok(row.to_vec())
        }
    })
}

fn rewrite_rows<F>(table: &[u8], part: &str, mut change: F) -> Result<Vec<u8>, ConvertError>
where
    F: FnMut(u32, &[u8]) -> Result<Vec<u8>, ConvertError>,
{
    let mut reader = Reader::from_reader(table);
    let mut writer = Writer::new(Vec::new());
    let mut depth = 0u32;
    let mut row = 0u32;
    loop {
        let event = reader
            .read_event()
            .map_err(|e| ConvertError::malformed_part(part, format!("invalid table XML: {e}")))?;
        if let Event::Start(start) = &event {
            if depth == 1 && start.local_name().as_ref() == b"tr" {
                let fragment = read_element_fragment(&mut reader, event.into_owned(), part)?;
                let changed = change(row, &fragment)?;
                writer.get_mut().extend_from_slice(&changed);
                row += 1;
                continue;
            }
            depth += 1;
        } else if matches!(event, Event::End(_)) {
            depth -= 1;
        }
        if matches!(event, Event::Eof) {
            break;
        }
        writer.write_event(event.into_owned()).map_err(xml_error)?;
    }
    Ok(writer.into_inner())
}

fn rewrite_empty_paragraph(
    start: &BytesStart<'_>,
    para_id: Option<&str>,
    text: Option<&str>,
) -> Result<Vec<u8>, ConvertError> {
    let start =
        if let Some(id) = para_id { replace_paragraph_ids(start, id)? } else { start.to_owned() };
    let mut writer = Writer::new(Vec::new());
    if let Some(text) = text {
        let name = String::from_utf8_lossy(start.name().as_ref()).into_owned();
        writer.write_event(Event::Start(start)).map_err(xml_error)?;
        writer.get_mut().extend_from_slice(
            format!(
                "<w:r><w:t{}>{}</w:t></w:r>",
                if text != text.trim() { " xml:space=\"preserve\"" } else { "" },
                quick_xml::escape::escape(text)
            )
            .as_bytes(),
        );
        writer.write_event(Event::End(BytesEnd::new(name))).map_err(xml_error)?;
    } else {
        writer.write_event(Event::Empty(start)).map_err(xml_error)?;
    }
    Ok(writer.into_inner())
}

fn rewrite_row(
    row: &[u8],
    cells: &[Option<String>],
    ids: Option<&[String]>,
    part: &str,
) -> Result<Vec<u8>, ConvertError> {
    let mut reader = Reader::from_reader(row);
    let mut writer = Writer::new(Vec::new());
    let mut depth = 0u32;
    let mut cell: Option<usize> = None;
    let mut cell_count = 0usize;
    let mut first_direct_p = false;
    let mut id_index = 0usize;
    loop {
        let event = reader
            .read_event()
            .map_err(|e| ConvertError::malformed_part(part, format!("invalid row XML: {e}")))?;
        if let Event::Start(start) = &event {
            if depth == 1 && start.local_name().as_ref() == b"tc" {
                cell = Some(cell_count);
                cell_count += 1;
                first_direct_p = true;
            }
            if start.local_name().as_ref() == b"p" {
                let direct = depth == 2 && cell.is_some() && first_direct_p;
                if direct {
                    first_direct_p = false;
                }
                let fragment = read_element_fragment(&mut reader, event.into_owned(), part)?;
                let id = ids.map(|all| all[id_index].as_str());
                id_index += 1;
                let text =
                    direct.then(|| cells.get(cell.unwrap())).flatten().and_then(Option::as_deref);
                let changed = rewrite_paragraph(&fragment, id, text, part)?;
                writer.get_mut().extend_from_slice(&changed);
                continue;
            }
            depth += 1;
        } else if let Event::Empty(start) = &event
            && start.local_name().as_ref() == b"p"
        {
            let direct = depth == 2 && cell.is_some() && first_direct_p;
            if direct {
                first_direct_p = false;
            }
            let id = ids.map(|all| all[id_index].as_str());
            id_index += 1;
            let text =
                direct.then(|| cells.get(cell.unwrap())).flatten().and_then(Option::as_deref);
            let changed = rewrite_empty_paragraph(start, id, text)?;
            writer.get_mut().extend_from_slice(&changed);
            continue;
        } else if matches!(event, Event::End(_)) {
            if depth == 2 {
                cell = None;
            }
            depth -= 1;
        }
        if matches!(event, Event::Eof) {
            break;
        }
        writer.write_event(event.into_owned()).map_err(xml_error)?;
    }
    Ok(writer.into_inner())
}

fn rewrite_paragraph(
    bytes: &[u8],
    para_id: Option<&str>,
    text: Option<&str>,
    part: &str,
) -> Result<Vec<u8>, ConvertError> {
    let mut reader = Reader::from_reader(bytes);
    let mut writer = Writer::new(Vec::new());
    let mut first_event = true;
    let mut in_text = false;
    let mut text_index = 0usize;
    loop {
        let event = reader.read_event().map_err(|e| {
            ConvertError::malformed_part(part, format!("invalid paragraph XML: {e}"))
        })?;
        let event = match event {
            Event::Start(start) if first_event => {
                first_event = false;
                Event::Start(if let Some(id) = para_id {
                    replace_paragraph_ids(&start, id)?
                } else {
                    start.into_owned()
                })
            }
            Event::Start(start) if text.is_some() && start.local_name().as_ref() == b"t" => {
                in_text = true;
                let mut start = start.into_owned();
                if text_index == 0 && text.unwrap() != text.unwrap().trim() {
                    start.push_attribute(("xml:space", "preserve"));
                }
                Event::Start(start)
            }
            Event::Text(_) if in_text => Event::Text(
                BytesText::new(if text_index == 0 { text.unwrap() } else { "" }).into_owned(),
            ),
            Event::End(end) if text.is_some() && end.local_name().as_ref() == b"t" => {
                text_index += 1;
                in_text = false;
                Event::End(end.into_owned())
            }
            Event::End(end)
                if text.is_some() && end.local_name().as_ref() == b"p" && text_index == 0 =>
            {
                writer.get_mut().extend_from_slice(
                    format!(
                        "<w:r><w:t{}>{}</w:t></w:r>",
                        if text.unwrap() != text.unwrap().trim() {
                            " xml:space=\"preserve\""
                        } else {
                            ""
                        },
                        quick_xml::escape::escape(text.unwrap())
                    )
                    .as_bytes(),
                );
                Event::End(end.into_owned())
            }
            Event::Eof => break,
            other => other.into_owned(),
        };
        writer.write_event(event).map_err(xml_error)?;
    }
    Ok(writer.into_inner())
}

fn read_element_fragment(
    reader: &mut Reader<&[u8]>,
    first: Event<'static>,
    part: &str,
) -> Result<Vec<u8>, ConvertError> {
    let mut writer = Writer::new(Vec::new());
    writer.write_event(first).map_err(xml_error)?;
    let mut depth = 1u32;
    while depth > 0 {
        let event = reader.read_event().map_err(|e| {
            ConvertError::malformed_part(part, format!("invalid XML fragment: {e}"))
        })?;
        match &event {
            Event::Start(_) => depth += 1,
            Event::End(_) => depth -= 1,
            Event::Eof => return Err(ConvertError::malformed_part(part, "unclosed XML fragment")),
            _ => {}
        }
        writer.write_event(event.into_owned()).map_err(xml_error)?;
    }
    Ok(writer.into_inner())
}

fn count_elements(bytes: &[u8], local: &[u8], part: &str) -> Result<usize, ConvertError> {
    let mut reader = Reader::from_reader(bytes);
    let mut count = 0;
    loop {
        let event = reader
            .read_event()
            .map_err(|e| ConvertError::malformed_part(part, format!("invalid XML: {e}")))?;
        if matches!(&event, Event::Start(start) | Event::Empty(start) if start.local_name().as_ref() == local)
        {
            count += 1;
        }
        if matches!(event, Event::Eof) {
            break;
        }
    }
    Ok(count)
}

/// Replace a paragraph group with caller-identified clones of its first
/// member, preserving Glinda's template semantics without copying identities.
pub(super) fn expand_paragraph_group(
    bytes: &[u8],
    members: &[SourceLocator],
    values: &[(String, String)],
) -> Result<Vec<u8>, ConvertError> {
    if members.is_empty() || values.is_empty() {
        return Err(ConvertError::Unsupported(
            "paragraph group expansion requires members and values".into(),
        ));
    }
    for locator in members {
        validate_paragraph_locator(locator)?;
        if locator.part != members[0].part {
            return Err(ConvertError::Unsupported(
                "paragraph group members must be in one DOCX part".into(),
            ));
        }
    }
    let template = &members[0];
    if members.iter().any(|locator| locator.path[0] < template.path[0]) {
        return Err(ConvertError::Unsupported(
            "the first group member must be the source-order template".into(),
        ));
    }
    let mut fresh: Vec<String> = Vec::with_capacity(values.len());
    for (para_id, _) in values {
        let para_id = para_id.to_ascii_uppercase();
        if para_id.len() != 8 || !para_id.bytes().all(|byte| byte.is_ascii_hexdigit()) {
            return Err(ConvertError::Unsupported(
                "new DOCX paraId must be 8 hexadecimal digits".into(),
            ));
        }
        fresh.push(para_id);
    }
    let mut requested: std::collections::HashSet<&str> =
        std::collections::HashSet::with_capacity(fresh.len());
    if fresh.iter().any(|id| !requested.insert(id.as_str())) {
        return Err(ConvertError::Unsupported("new DOCX paraId is already in use".into()));
    }
    let removals: std::collections::HashSet<u32> =
        members[1..].iter().map(|locator| locator.path[0]).collect();

    let document = read_zip_part(bytes, &template.part)?;
    let edited_document = rewrite_paragraph_group(
        &document,
        template.path[0],
        &removals,
        &fresh,
        values,
        &requested,
        &template.part,
    )?;
    let edited =
        rewrite_zip_entries_removing(bytes, &[(template.part.clone(), edited_document)], &[])?;
    let reopened = super::parse_with_source(&edited)?;
    let present: std::collections::HashSet<&str> = reopened
        .source
        .nodes
        .iter()
        .filter(|node| {
            node.locator.kind == SourceNodeKind::Paragraph && node.locator.part == template.part
        })
        .filter_map(|node| node.locator.native_id.as_deref())
        .collect();
    if fresh.iter().any(|id| !present.contains(id.as_str())) {
        return Err(ConvertError::malformed("inserted DOCX paragraph did not retain its paraId"));
    }
    Ok(edited)
}

/// Replace a paragraph group in one streaming pass over one document part.
///
/// The template paragraph is captured once, every clone is written where the
/// template stood, and every other member paragraph is skipped. The caller
/// commits the archive once, so cost grows with the values, not with re-zips.
fn rewrite_paragraph_group(
    bytes: &[u8],
    template_index: u32,
    removals: &std::collections::HashSet<u32>,
    fresh: &[String],
    values: &[(String, String)],
    requested: &std::collections::HashSet<&str>,
    part: &str,
) -> Result<Vec<u8>, ConvertError> {
    let mut reader = Reader::from_reader(bytes);
    let mut writer = Writer::new(Vec::with_capacity(bytes.len()));
    let mut paragraph: Option<u32> = None;
    let mut template_found = false;
    let mut removed = 0usize;
    loop {
        let event = reader
            .read_event()
            .map_err(|e| ConvertError::malformed_part(part, format!("invalid XML: {e}")))?;
        if let Event::Empty(start) = &event
            && matches!(start.local_name().as_ref(), b"p" | b"tr")
            && para_id_is_listed(start, requested)?
        {
            return Err(ConvertError::Unsupported("new DOCX paraId is already in use".into()));
        }
        // A self-closing <w:p/> is a paragraph too: the reader numbers it, so the writer must.
        if matches!(&event, Event::Empty(start) if start.local_name().as_ref() == b"p") {
            let index = paragraph.map_or(0, |value: u32| value + 1);
            paragraph = Some(index);
            if index == template_index {
                return Err(ConvertError::Unsupported(
                    "the DOCX template paragraph is empty, so there is nothing to repeat".into(),
                ));
            }
            if removals.contains(&index) {
                removed += 1;
                continue;
            }
        }
        if matches!(&event, Event::Start(start) if start.local_name().as_ref() == b"p") {
            let index = paragraph.map_or(0, |value: u32| value + 1);
            paragraph = Some(index);
            let is_template = index == template_index;
            let is_removed = !is_template && removals.contains(&index);
            if !is_removed
                && let Event::Start(start) = &event
                && para_id_is_listed(start, requested)?
            {
                return Err(ConvertError::Unsupported("new DOCX paraId is already in use".into()));
            }
            if is_template {
                template_found = true;
                let template = read_element_fragment(&mut reader, event.into_owned(), part)?;
                for (para_id, (_, text)) in fresh.iter().zip(values) {
                    let clone = clone_paragraph(&template, para_id, text, part)?;
                    writer.get_mut().extend_from_slice(&clone);
                }
                continue;
            }
            if is_removed {
                removed += 1;
                skip_element(&mut reader, part)?;
                continue;
            }
        }
        if matches!(event, Event::Eof) {
            break;
        }
        writer.write_event(event.into_owned()).map_err(xml_error)?;
    }
    if !template_found || removed != removals.len() {
        return Err(ConvertError::Unsupported("DOCX paragraph locator was not found".into()));
    }
    Ok(writer.into_inner())
}

/// Report whether one element's `w:paraId` is one of the listed IDs, comparing
/// case-insensitively without allocating per element.
fn para_id_is_listed<Q>(
    start: &BytesStart<'_>,
    listed: &std::collections::HashSet<Q>,
) -> Result<bool, ConvertError>
where
    Q: std::borrow::Borrow<str> + Eq + std::hash::Hash,
{
    for attribute in start.attributes() {
        let attribute = attribute
            .map_err(|e| ConvertError::malformed(format!("invalid XML attribute: {e}")))?;
        if attribute.key.local_name().as_ref() != b"paraId" {
            continue;
        }
        let value = attribute.value.as_ref();
        if value.len() != 8 {
            return Ok(false);
        }
        let mut upper = [0u8; 8];
        for (slot, byte) in upper.iter_mut().zip(value) {
            *slot = byte.to_ascii_uppercase();
        }
        return Ok(std::str::from_utf8(&upper).is_ok_and(|id| listed.contains(id)));
    }
    Ok(false)
}

/// Consume every event of the element whose start event was just read.
fn skip_element(reader: &mut Reader<&[u8]>, part: &str) -> Result<(), ConvertError> {
    let mut depth = 1u32;
    while depth > 0 {
        match reader
            .read_event()
            .map_err(|e| ConvertError::malformed_part(part, format!("invalid XML: {e}")))?
        {
            Event::Start(_) => depth += 1,
            Event::End(_) => depth -= 1,
            Event::Eof => {
                return Err(ConvertError::malformed_part(part, "paragraph ends at end of file"));
            }
            _ => {}
        }
    }
    Ok(())
}

/// Replace an addressed image-and-caption template with caller-provided pairs.
///
/// `para_ids` contains 2 fresh IDs per item, in image-then-caption order. Image
/// bytes cross the Rust boundary directly; AnyDoc never reads caller paths.
pub(super) fn expand_image_caption_pairs(
    bytes: &[u8],
    caption: &SourceLocator,
    items: &[(Vec<u8>, String)],
    para_ids: &[String],
) -> Result<Vec<u8>, ConvertError> {
    validate_paragraph_locator(caption)?;
    if items.is_empty() {
        return Err(ConvertError::Unsupported(
            "image-caption expansion needs at least one item".into(),
        ));
    }
    if caption.path[0] == 0 {
        return Err(ConvertError::Unsupported("caption has no preceding image paragraph".into()));
    }
    let ids = validate_fresh_para_ids(bytes, para_ids)?;
    let required = items.len() * 2;
    if ids.len() != required {
        return Err(ConvertError::Unsupported(format!(
            "image-caption expansion needs {required} fresh paraIds in image-caption source order"
        )));
    }

    let document = read_zip_part(bytes, &caption.part)?;
    let image_index = caption.path[0] - 1;
    let (image_template, caption_template) =
        adjacent_paragraph_templates(&document, image_index, caption.path[0], &caption.part)?;
    let template_rel = paragraph_image_relationship(&image_template, &caption.part)?;
    let rels_part = crate::package::relationships::rels_part_for(&caption.part);
    let relationships = read_zip_part(bytes, &rels_part)?;
    let template_target = relationship_target(&relationships, &template_rel, &rels_part)?;
    let resolved_template = crate::package::path::resolve(&caption.part, &template_target)?.path;
    let extension = resolved_template.rsplit_once('.').map_or("bin", |(_, ext)| ext);
    let first_rel = next_relationship_number(&relationships)?;

    let mut clones = Vec::with_capacity(items.len() * 2);
    let mut relationship_additions = Vec::with_capacity(items.len());
    let mut media_additions = Vec::with_capacity(items.len());
    for (next_rel, (ordinal, (image, text))) in (first_rel..).zip(items.iter().enumerate()) {
        let (width, height) = png_dimensions(image).ok_or_else(|| {
            ConvertError::Unsupported("image-caption expansion requires PNG image bytes".into())
        })?;
        let display_width = 3_291_840u64;
        let display_height = display_width * u64::from(height) / u64::from(width);
        let rel_id = format!("rId{next_rel}");
        let media_name = format!("word/media/image_anydoc_{next_rel}.{extension}");
        clones.push(clone_image_paragraph(CloneImageParagraph {
            bytes: &image_template,
            para_id: &ids[ordinal * 2],
            old_rel: &template_rel,
            new_rel: &rel_id,
            caption: text,
            drawing_id: next_rel,
            width: display_width,
            height: display_height,
            part: &caption.part,
        })?);
        clones.push(clone_paragraph(
            &caption_template,
            &ids[ordinal * 2 + 1],
            text,
            &caption.part,
        )?);
        relationship_additions.push((rel_id, media_name.trim_start_matches("word/").to_string()));
        media_additions.push((media_name, image.clone()));
    }
    let edited_document = replace_adjacent_paragraphs(
        &document,
        image_index,
        caption.path[0],
        &clones,
        &caption.part,
    )?;
    let edited_relationships =
        replace_image_relationships(&relationships, &template_rel, &relationship_additions)?;
    let mut replacements =
        vec![(caption.part.clone(), edited_document), (rels_part, edited_relationships)];
    replacements.append(&mut media_additions);
    let edited = rewrite_zip_entries_removing(bytes, &replacements, &[resolved_template])?;
    super::parse(&edited)?;
    Ok(edited)
}

fn adjacent_paragraph_templates(
    bytes: &[u8],
    image_index: u32,
    caption_index: u32,
    part: &str,
) -> Result<(Vec<u8>, Vec<u8>), ConvertError> {
    let mut reader = Reader::from_reader(bytes);
    let mut index = 0u32;
    let mut found = Vec::new();
    loop {
        let event = reader
            .read_event()
            .map_err(|e| ConvertError::malformed_part(part, format!("invalid XML: {e}")))?;
        if let Event::Start(start) = &event
            && start.local_name().as_ref() == b"p"
        {
            let current = index;
            index += 1;
            if current == image_index || current == caption_index {
                let mut fragment = Writer::new(Vec::new());
                fragment.write_event(event.clone().into_owned()).map_err(xml_error)?;
                let mut depth = 1u32;
                while depth > 0 {
                    let nested = reader.read_event().map_err(|e| {
                        ConvertError::malformed_part(part, format!("invalid XML: {e}"))
                    })?;
                    match &nested {
                        Event::Start(_) => depth += 1,
                        Event::End(_) => depth -= 1,
                        Event::Eof => {
                            return Err(ConvertError::malformed_part(part, "unclosed paragraph"));
                        }
                        _ => {}
                    }
                    fragment.write_event(nested.into_owned()).map_err(xml_error)?;
                }
                found.push((current, fragment.into_inner()));
            }
        }
        if matches!(event, Event::Eof) {
            break;
        }
    }
    let image = found.iter().find(|(i, _)| *i == image_index).map(|(_, p)| p.clone());
    let caption = found.iter().find(|(i, _)| *i == caption_index).map(|(_, p)| p.clone());
    match (image, caption) {
        (Some(image), Some(caption)) => Ok((image, caption)),
        _ => Err(ConvertError::Unsupported("image-caption template was not found".into())),
    }
}

fn paragraph_image_relationship(bytes: &[u8], part: &str) -> Result<String, ConvertError> {
    let mut reader = Reader::from_reader(bytes);
    loop {
        match reader.read_event().map_err(|e| {
            ConvertError::malformed_part(part, format!("invalid image paragraph: {e}"))
        })? {
            Event::Start(start) | Event::Empty(start) if start.local_name().as_ref() == b"blip" => {
                for attribute in start.attributes() {
                    let attribute = attribute.map_err(|e| {
                        ConvertError::malformed(format!("invalid image attribute: {e}"))
                    })?;
                    if attribute.key.local_name().as_ref() == b"embed" {
                        return Ok(String::from_utf8_lossy(attribute.value.as_ref()).into_owned());
                    }
                }
            }
            Event::Eof => break,
            _ => {}
        }
    }
    Err(ConvertError::Unsupported("paragraph before caption has no embedded image".into()))
}

fn relationship_target(bytes: &[u8], rel_id: &str, part: &str) -> Result<String, ConvertError> {
    let root = crate::package::xml::parse_xml(bytes)?;
    root.child_elems()
        .find(|e| e.local == "Relationships")
        .into_iter()
        .flat_map(|e| e.child_elems())
        .find(|e| e.local == "Relationship" && e.attr_any("Id") == Some(rel_id))
        .and_then(|e| e.attr_any("Target"))
        .map(str::to_string)
        .ok_or_else(|| {
            ConvertError::malformed_part(part, "image relationship target was not found")
        })
}

fn next_relationship_number(bytes: &[u8]) -> Result<u32, ConvertError> {
    let root = crate::package::xml::parse_xml(bytes)?;
    Ok(root
        .child_elems()
        .flat_map(|e| e.child_elems())
        .filter_map(|e| e.attr_any("Id"))
        .filter_map(|id| id.strip_prefix("rId"))
        .filter_map(|id| id.parse::<u32>().ok())
        .max()
        .unwrap_or(0)
        + 1)
}

struct CloneImageParagraph<'a> {
    bytes: &'a [u8],
    para_id: &'a str,
    old_rel: &'a str,
    new_rel: &'a str,
    caption: &'a str,
    drawing_id: u32,
    width: u64,
    height: u64,
    part: &'a str,
}

fn clone_image_paragraph(params: CloneImageParagraph<'_>) -> Result<Vec<u8>, ConvertError> {
    let CloneImageParagraph {
        bytes,
        para_id,
        old_rel,
        new_rel,
        caption,
        drawing_id,
        width,
        height,
        part,
    } = params;
    let mut reader = Reader::from_reader(bytes);
    let mut writer = Writer::new(Vec::new());
    let mut first = true;
    loop {
        let event = reader.read_event().map_err(|e| {
            ConvertError::malformed_part(part, format!("invalid image paragraph: {e}"))
        })?;
        let event = match event {
            Event::Start(start) if first => {
                first = false;
                Event::Start(replace_paragraph_ids(&start, para_id)?)
            }
            Event::Start(start) if start.local_name().as_ref() == b"blip" => {
                Event::Start(replace_embed_attribute(&start, old_rel, new_rel)?)
            }
            Event::Empty(start) if start.local_name().as_ref() == b"blip" => {
                Event::Empty(replace_embed_attribute(&start, old_rel, new_rel)?)
            }
            Event::Start(start)
                if matches!(
                    start.local_name().as_ref(),
                    b"extent" | b"ext" | b"docPr" | b"cNvPr"
                ) =>
            {
                Event::Start(replace_drawing_attributes(
                    &start, caption, drawing_id, width, height,
                )?)
            }
            Event::Empty(start)
                if matches!(
                    start.local_name().as_ref(),
                    b"extent" | b"ext" | b"docPr" | b"cNvPr"
                ) =>
            {
                Event::Empty(replace_drawing_attributes(
                    &start, caption, drawing_id, width, height,
                )?)
            }
            Event::Eof => break,
            other => other.into_owned(),
        };
        writer.write_event(event).map_err(xml_error)?;
    }
    Ok(writer.into_inner())
}

fn png_dimensions(bytes: &[u8]) -> Option<(u32, u32)> {
    (bytes.len() >= 24
        && bytes[..8] == [137, 80, 78, 71, 13, 10, 26, 10]
        && &bytes[12..16] == b"IHDR")
        .then(|| {
            (
                u32::from_be_bytes(bytes[16..20].try_into().unwrap()),
                u32::from_be_bytes(bytes[20..24].try_into().unwrap()),
            )
        })
        .filter(|(width, height)| *width > 0 && *height > 0)
}

fn replace_drawing_attributes(
    start: &BytesStart<'_>,
    caption: &str,
    drawing_id: u32,
    width: u64,
    height: u64,
) -> Result<BytesStart<'static>, ConvertError> {
    let name = String::from_utf8_lossy(start.name().as_ref()).into_owned();
    let local = start.local_name();
    let mut output = BytesStart::new(name);
    for attribute in start.attributes() {
        let attribute = attribute
            .map_err(|e| ConvertError::malformed(format!("invalid drawing attribute: {e}")))?;
        let key = attribute.key.local_name();
        if matches!(local.as_ref(), b"extent" | b"ext") && key.as_ref() == b"cx" {
            output.push_attribute(("cx", width.to_string().as_str()));
        } else if matches!(local.as_ref(), b"extent" | b"ext") && key.as_ref() == b"cy" {
            output.push_attribute(("cy", height.to_string().as_str()));
        } else if matches!(local.as_ref(), b"docPr" | b"cNvPr") && key.as_ref() == b"id" {
            output.push_attribute(("id", drawing_id.to_string().as_str()));
        } else if matches!(local.as_ref(), b"docPr" | b"cNvPr") && key.as_ref() == b"name" {
            output.push_attribute(("name", caption));
        } else if local.as_ref() == b"docPr" && key.as_ref() == b"descr" {
            output.push_attribute(("descr", caption));
        } else {
            output.push_attribute(attribute);
        }
    }
    if local.as_ref() == b"docPr"
        && !start.attributes().flatten().any(|a| a.key.local_name().as_ref() == b"descr")
    {
        output.push_attribute(("descr", caption));
    }
    Ok(output)
}

fn replace_embed_attribute(
    start: &BytesStart<'_>,
    old_rel: &str,
    new_rel: &str,
) -> Result<BytesStart<'static>, ConvertError> {
    let name = String::from_utf8_lossy(start.name().as_ref()).into_owned();
    let mut output = BytesStart::new(name);
    for attribute in start.attributes() {
        let attribute = attribute
            .map_err(|e| ConvertError::malformed(format!("invalid image attribute: {e}")))?;
        if attribute.key.local_name().as_ref() == b"embed"
            && attribute.value.as_ref() == old_rel.as_bytes()
        {
            output.push_attribute(("r:embed", new_rel));
        } else {
            output.push_attribute(attribute);
        }
    }
    Ok(output)
}

fn replace_adjacent_paragraphs(
    bytes: &[u8],
    image_index: u32,
    caption_index: u32,
    clones: &[Vec<u8>],
    part: &str,
) -> Result<Vec<u8>, ConvertError> {
    let mut reader = Reader::from_reader(bytes);
    let mut writer = Writer::new(Vec::new());
    let mut index = 0u32;
    loop {
        let event = reader
            .read_event()
            .map_err(|e| ConvertError::malformed_part(part, format!("invalid XML: {e}")))?;
        if let Event::Start(start) = &event
            && start.local_name().as_ref() == b"p"
        {
            let current = index;
            index += 1;
            if current == image_index || current == caption_index {
                let mut depth = 1u32;
                while depth > 0 {
                    match reader.read_event().map_err(|e| {
                        ConvertError::malformed_part(part, format!("invalid XML: {e}"))
                    })? {
                        Event::Start(_) => depth += 1,
                        Event::End(_) => depth -= 1,
                        Event::Eof => {
                            return Err(ConvertError::malformed_part(part, "unclosed paragraph"));
                        }
                        _ => {}
                    }
                }
                if current == image_index {
                    for clone in clones {
                        let mut clone_reader = Reader::from_reader(clone.as_slice());
                        loop {
                            let cloned = clone_reader.read_event().map_err(|e| {
                                ConvertError::malformed_part(
                                    part,
                                    format!("invalid cloned paragraph: {e}"),
                                )
                            })?;
                            if matches!(cloned, Event::Eof) {
                                break;
                            }
                            writer.write_event(cloned.into_owned()).map_err(xml_error)?;
                        }
                    }
                }
                continue;
            }
        }
        if matches!(event, Event::Eof) {
            break;
        }
        writer.write_event(event.into_owned()).map_err(xml_error)?;
    }
    Ok(writer.into_inner())
}

fn replace_image_relationships(
    bytes: &[u8],
    removed_id: &str,
    additions: &[(String, String)],
) -> Result<Vec<u8>, ConvertError> {
    let mut reader = Reader::from_reader(bytes);
    let mut writer = Writer::new(Vec::new());
    loop {
        let event = reader
            .read_event()
            .map_err(|e| ConvertError::malformed(format!("invalid relationships XML: {e}")))?;
        if let Event::Empty(start) = &event
            && start.local_name().as_ref() == b"Relationship"
            && start.attributes().flatten().any(|attribute| {
                attribute.key.local_name().as_ref() == b"Id"
                    && attribute.value.as_ref() == removed_id.as_bytes()
            })
        {
            continue;
        }
        if let Event::End(end) = &event
            && end.local_name().as_ref() == b"Relationships"
        {
            for (id, target) in additions {
                let mut rel = BytesStart::new("Relationship");
                rel.push_attribute(("Id", id.as_str()));
                rel.push_attribute((
                    "Type",
                    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image",
                ));
                rel.push_attribute(("Target", target.as_str()));
                writer.write_event(Event::Empty(rel)).map_err(xml_error)?;
            }
        }
        if matches!(event, Event::Eof) {
            break;
        }
        writer.write_event(event.into_owned()).map_err(xml_error)?;
    }
    Ok(writer.into_inner())
}

fn rewrite_zip_entries_removing(
    bytes: &[u8],
    entries: &[(String, Vec<u8>)],
    removals: &[String],
) -> Result<Vec<u8>, ConvertError> {
    let mut archive = zip::ZipArchive::new(Cursor::new(bytes))
        .map_err(|e| ConvertError::malformed(format!("not a readable zip archive: {e}")))?;
    let mut output = zip::ZipWriter::new(Cursor::new(Vec::new()));
    let dropped: std::collections::HashSet<&str> = removals.iter().map(String::as_str).collect();
    let replacements: std::collections::HashMap<&str, &[u8]> =
        entries.iter().map(|(name, bytes)| (name.as_str(), bytes.as_slice())).collect();
    let mut written: std::collections::HashSet<&str> =
        std::collections::HashSet::with_capacity(entries.len());
    for index in 0..archive.len() {
        let file = archive.by_index(index).map_err(|e| {
            ConvertError::malformed(format!("unreadable archive entry {index}: {e}"))
        })?;
        if dropped.contains(file.name()) {
            continue;
        }
        if let Some((name, replacement)) = replacements.get_key_value(file.name()) {
            output
                .start_file(
                    *name,
                    zip::write::SimpleFileOptions::default().compression_method(file.compression()),
                )
                .map_err(zip_error)?;
            output.write_all(replacement)?;
            written.insert(*name);
        } else {
            output.raw_copy_file(file).map_err(zip_error)?;
        }
    }
    for (name, contents) in entries {
        if written.insert(name.as_str()) {
            output.start_file(name, zip::write::SimpleFileOptions::default()).map_err(zip_error)?;
            output.write_all(contents)?;
        }
    }
    output.finish().map_err(zip_error).map(|cursor| cursor.into_inner())
}

fn insert_cloned_paragraph(
    bytes: &[u8],
    target: u32,
    para_id: &str,
    text: &str,
    part: &str,
) -> Result<Vec<u8>, ConvertError> {
    let mut reader = Reader::from_reader(bytes);
    let mut writer = Writer::new(Vec::new());
    let mut paragraph = None;
    let mut found = false;
    loop {
        let event = reader
            .read_event()
            .map_err(|e| ConvertError::malformed_part(part, format!("invalid XML: {e}")))?;
        // A self-closing <w:p/> is a paragraph too: the reader numbers it, so the writer must.
        if let Event::Empty(start) = &event
            && start.local_name().as_ref() == b"p"
        {
            paragraph = Some(paragraph.map_or(0, |value: u32| value + 1));
            if paragraph == Some(target) {
                return Err(ConvertError::Unsupported("the DOCX paragraph is empty, so there is no paragraph to copy".into()));
            }
        }
        if let Event::Start(start) = &event
            && start.local_name().as_ref() == b"p"
        {
            paragraph = Some(paragraph.map_or(0, |value: u32| value + 1));
            if paragraph == Some(target) {
                found = true;
                let mut fragment = Writer::new(Vec::new());
                fragment.write_event(event.clone().into_owned()).map_err(xml_error)?;
                writer.write_event(event.into_owned()).map_err(xml_error)?;
                let mut depth = 1u32;
                while depth > 0 {
                    let nested = reader.read_event().map_err(|e| {
                        ConvertError::malformed_part(part, format!("invalid XML: {e}"))
                    })?;
                    match &nested {
                        Event::Start(_) => depth += 1,
                        Event::End(_) => depth -= 1,
                        Event::Eof => {
                            return Err(ConvertError::malformed_part(part, "unclosed paragraph"));
                        }
                        _ => {}
                    }
                    fragment.write_event(nested.clone().into_owned()).map_err(xml_error)?;
                    writer.write_event(nested.into_owned()).map_err(xml_error)?;
                }
                let clone = clone_paragraph(&fragment.into_inner(), para_id, text, part)?;
                let mut clone_reader = Reader::from_reader(clone.as_slice());
                loop {
                    let cloned = clone_reader.read_event().map_err(|e| {
                        ConvertError::malformed_part(part, format!("invalid cloned paragraph: {e}"))
                    })?;
                    if matches!(cloned, Event::Eof) {
                        break;
                    }
                    writer.write_event(cloned.into_owned()).map_err(xml_error)?;
                }
                continue;
            }
        }
        if matches!(event, Event::Eof) {
            break;
        }
        writer.write_event(event.into_owned()).map_err(xml_error)?;
    }
    if !found {
        return Err(ConvertError::Unsupported("DOCX paragraph locator was not found".into()));
    }
    Ok(writer.into_inner())
}

fn clone_paragraph(
    bytes: &[u8],
    para_id: &str,
    text: &str,
    part: &str,
) -> Result<Vec<u8>, ConvertError> {
    let mut reader = Reader::from_reader(bytes);
    let mut writer = Writer::new(Vec::new());
    let mut first = true;
    let mut text_node = 0u32;
    let mut inside_text = false;
    let mut wrote_text = false;
    loop {
        let event = reader
            .read_event()
            .map_err(|e| ConvertError::malformed_part(part, format!("invalid paragraph: {e}")))?;
        let event = match event {
            Event::Start(start) if first => {
                first = false;
                Event::Start(replace_paragraph_ids(&start, para_id)?)
            }
            Event::Start(start) if start.local_name().as_ref() == b"t" => {
                inside_text = true;
                wrote_text = false;
                Event::Start(start.into_owned())
            }
            Event::Text(_) if inside_text => {
                wrote_text = true;
                if text_node == 0 {
                    Event::Text(BytesText::new(text).into_owned())
                } else {
                    text_node += 1;
                    continue;
                }
            }
            Event::End(end) if end.local_name().as_ref() == b"t" => {
                if !wrote_text && text_node == 0 {
                    writer.write_event(Event::Text(BytesText::new(text))).map_err(xml_error)?;
                }
                text_node += 1;
                inside_text = false;
                Event::End(end.into_owned())
            }
            Event::Eof => break,
            other => other.into_owned(),
        };
        writer.write_event(event).map_err(xml_error)?;
    }
    if text_node == 0 {
        return Err(ConvertError::Unsupported(
            "Glinda-compatible insertion currently requires a text node in the template paragraph"
                .into(),
        ));
    }
    Ok(writer.into_inner())
}

fn replace_paragraph_ids(
    start: &BytesStart<'_>,
    para_id: &str,
) -> Result<BytesStart<'static>, ConvertError> {
    let name = String::from_utf8_lossy(start.name().as_ref()).into_owned();
    let mut output = BytesStart::new(name);
    for attribute in start.attributes() {
        let attribute = attribute
            .map_err(|e| ConvertError::malformed(format!("invalid XML attribute: {e}")))?;
        let local = attribute.key.local_name();
        if local.as_ref() != b"paraId" && local.as_ref() != b"textId" {
            output.push_attribute(attribute);
        }
    }
    output.push_attribute(("w14:paraId", para_id));
    Ok(output)
}

fn validate_paragraph_locator(locator: &SourceLocator) -> Result<(), ConvertError> {
    if locator.format != "docx"
        || locator.kind != SourceNodeKind::Paragraph
        || locator.path.len() != 1
        || locator.part.is_empty()
    {
        return Err(ConvertError::Unsupported(
            "operation requires a DOCX paragraph locator".into(),
        ));
    }
    Ok(())
}

fn remove_paragraph(bytes: &[u8], target: u32, part: &str) -> Result<Vec<u8>, ConvertError> {
    let mut reader = Reader::from_reader(bytes);
    let mut writer = Writer::new(Vec::new());
    let mut paragraph = None;
    let mut found = false;
    loop {
        let event = reader
            .read_event()
            .map_err(|e| ConvertError::malformed_part(part, format!("invalid XML: {e}")))?;
        // A self-closing <w:p/> is a paragraph too: the reader numbers it, so the writer must.
        if let Event::Empty(start) = &event
            && start.local_name().as_ref() == b"p"
        {
            paragraph = Some(paragraph.map_or(0, |value: u32| value + 1));
            if paragraph == Some(target) {
                found = true;
                continue;
            }
        }
        if let Event::Start(start) = &event
            && start.local_name().as_ref() == b"p"
        {
            paragraph = Some(paragraph.map_or(0, |value: u32| value + 1));
            if paragraph == Some(target) {
                found = true;
                let mut depth = 1u32;
                while depth > 0 {
                    match reader.read_event().map_err(|e| {
                        ConvertError::malformed_part(part, format!("invalid XML: {e}"))
                    })? {
                        Event::Start(_) => depth += 1,
                        Event::End(_) => depth -= 1,
                        Event::Eof => {
                            return Err(ConvertError::malformed_part(
                                part,
                                "paragraph ends at end of file",
                            ));
                        }
                        _ => {}
                    }
                }
                continue;
            }
        }
        if matches!(event, Event::Eof) {
            break;
        }
        writer.write_event(event.into_owned()).map_err(xml_error)?;
    }
    if !found {
        return Err(ConvertError::Unsupported("DOCX paragraph locator was not found".into()));
    }
    Ok(writer.into_inner())
}

fn rewrite_paragraph_level(
    bytes: &[u8],
    target: u32,
    level: u32,
    part: &str,
) -> Result<Vec<u8>, ConvertError> {
    let mut reader = Reader::from_reader(bytes);
    let mut writer = Writer::new(Vec::new());
    let mut paragraph = None;
    let mut paragraph_depth = 0u32;
    let mut changed = false;
    loop {
        let event = reader
            .read_event()
            .map_err(|e| ConvertError::malformed_part(part, format!("invalid XML: {e}")))?;
        let event = match event {
            Event::Start(start) if start.local_name().as_ref() == b"p" => {
                paragraph = Some(paragraph.map_or(0, |value: u32| value + 1));
                if paragraph == Some(target) {
                    paragraph_depth = 1;
                }
                Event::Start(start.into_owned())
            }
            // A self-closing <w:p/> is a paragraph too: the reader numbers it, so the writer must.
            Event::Empty(start) if start.local_name().as_ref() == b"p" => {
                paragraph = Some(paragraph.map_or(0, |value: u32| value + 1));
                Event::Empty(start.into_owned())
            }
            Event::Start(start) if paragraph_depth > 0 => {
                paragraph_depth += 1;
                if !changed && start.local_name().as_ref() == b"ilvl" {
                    changed = true;
                    Event::Start(replace_val_attribute(&start, level)?)
                } else {
                    Event::Start(start.into_owned())
                }
            }
            Event::Empty(start)
                if paragraph_depth > 0 && start.local_name().as_ref() == b"ilvl" =>
            {
                changed = true;
                Event::Empty(replace_val_attribute(&start, level)?)
            }
            Event::End(end) if paragraph_depth > 0 => {
                paragraph_depth -= 1;
                Event::End(end.into_owned())
            }
            Event::Eof => break,
            other => other.into_owned(),
        };
        writer.write_event(event).map_err(xml_error)?;
    }
    if !changed {
        return Err(ConvertError::Unsupported(
            "paragraph is not in a numbered list, so it has no level to set".into(),
        ));
    }
    Ok(writer.into_inner())
}

fn replace_val_attribute(
    start: &BytesStart<'_>,
    level: u32,
) -> Result<BytesStart<'static>, ConvertError> {
    let name = String::from_utf8_lossy(start.name().as_ref()).into_owned();
    let mut output = BytesStart::new(name);
    for attribute in start.attributes() {
        let attribute = attribute
            .map_err(|e| ConvertError::malformed(format!("invalid XML attribute: {e}")))?;
        if attribute.key.local_name().as_ref() != b"val" {
            output.push_attribute(attribute);
        }
    }
    output.push_attribute(("w:val", level.to_string().as_str()));
    Ok(output)
}

fn rewrite_marked_paragraph(
    bytes: &[u8],
    target: u32,
    marked: &str,
    part: &str,
) -> Result<Vec<u8>, ConvertError> {
    let mut reader = Reader::from_reader(bytes);
    let mut writer = Writer::new(Vec::new());
    let mut paragraph = None;
    loop {
        let event = reader
            .read_event()
            .map_err(|e| ConvertError::malformed_part(part, format!("invalid XML: {e}")))?;
        // A self-closing <w:p/> is a paragraph too: the reader numbers it, so the writer must.
        if let Event::Empty(start) = &event
            && start.local_name().as_ref() == b"p"
        {
            paragraph = Some(paragraph.map_or(0, |value: u32| value + 1));
            if paragraph == Some(target) {
                return Err(ConvertError::Unsupported("the DOCX paragraph is empty, so it has no text to mark".into()));
            }
        }
        if let Event::Start(start) = &event
            && start.local_name().as_ref() == b"p"
        {
            paragraph = Some(paragraph.map_or(0, |value: u32| value + 1));
            if paragraph == Some(target) {
                let mut fragment = Writer::new(Vec::new());
                fragment.write_event(event.into_owned()).map_err(xml_error)?;
                let mut depth = 1u32;
                while depth > 0 {
                    let nested = reader.read_event().map_err(|e| {
                        ConvertError::malformed_part(part, format!("invalid XML: {e}"))
                    })?;
                    match &nested {
                        Event::Start(_) => depth += 1,
                        Event::End(_) => depth -= 1,
                        Event::Eof => {
                            return Err(ConvertError::malformed_part(
                                part,
                                "paragraph ends at end of file",
                            ));
                        }
                        _ => {}
                    }
                    fragment.write_event(nested.into_owned()).map_err(xml_error)?;
                }
                let rewritten = rewrite_paragraph_fragment(&fragment.into_inner(), marked, part)?;
                let mut nested_reader = Reader::from_reader(rewritten.as_slice());
                loop {
                    let nested = nested_reader.read_event().map_err(|e| {
                        ConvertError::malformed_part(part, format!("invalid rewritten XML: {e}"))
                    })?;
                    if matches!(nested, Event::Eof) {
                        break;
                    }
                    writer.write_event(nested.into_owned()).map_err(xml_error)?;
                }
                continue;
            }
        }
        if matches!(event, Event::Eof) {
            break;
        }
        writer.write_event(event.into_owned()).map_err(xml_error)?;
    }
    if paragraph.is_none_or(|last| last < target) {
        return Err(ConvertError::Unsupported("DOCX paragraph locator was not found".into()));
    }
    Ok(writer.into_inner())
}

#[allow(clippy::too_many_arguments)]
fn rewrite_tracked_paragraph(
    bytes: &[u8],
    target: u32,
    original: &str,
    replacement: &str,
    author: &str,
    date: &str,
    revision_id: u64,
    part: &str,
) -> Result<Vec<u8>, ConvertError> {
    let mut reader = Reader::from_reader(bytes);
    let mut writer = Writer::new(Vec::with_capacity(bytes.len() + replacement.len() + 256));
    let mut paragraph = None;
    let mut found = false;
    loop {
        let event = reader
            .read_event()
            .map_err(|e| ConvertError::malformed_part(part, format!("invalid XML: {e}")))?;
        // A self-closing <w:p/> is a paragraph too: the reader numbers it, so the writer must.
        if let Event::Empty(start) = &event
            && start.local_name().as_ref() == b"p"
        {
            paragraph = Some(paragraph.map_or(0, |value: u32| value + 1));
            if paragraph == Some(target) {
                return Err(ConvertError::Unsupported("the DOCX paragraph is empty, so it has no text to track".into()));
            }
        }
        if let Event::Start(start) = &event
            && start.local_name().as_ref() == b"p"
        {
            paragraph = Some(paragraph.map_or(0, |value: u32| value + 1));
            if paragraph == Some(target) {
                found = true;
                let fragment = read_element_fragment(&mut reader, event.into_owned(), part)?;
                let changed = rewrite_tracked_paragraph_fragment(
                    &fragment,
                    original,
                    replacement,
                    author,
                    date,
                    revision_id,
                    part,
                )?;
                writer.get_mut().extend_from_slice(&changed);
                continue;
            }
        }
        if matches!(event, Event::Eof) {
            break;
        }
        writer.write_event(event.into_owned()).map_err(xml_error)?;
    }
    if !found {
        return Err(ConvertError::Unsupported("DOCX paragraph locator was not found".into()));
    }
    Ok(writer.into_inner())
}

fn rewrite_tracked_paragraph_fragment(
    bytes: &[u8],
    original: &str,
    replacement: &str,
    author: &str,
    date: &str,
    revision_id: u64,
    part: &str,
) -> Result<Vec<u8>, ConvertError> {
    let mut reader = Reader::from_reader(bytes);
    let mut writer = Writer::new(Vec::with_capacity(bytes.len() + replacement.len() + 256));
    let mut depth = 0u32;
    let mut matches = 0usize;
    let mut changed = false;
    loop {
        let event = reader
            .read_event()
            .map_err(|e| ConvertError::malformed_part(part, format!("invalid paragraph: {e}")))?;
        if let Event::Start(start) = &event
            && depth == 1
            && start.local_name().as_ref() == b"r"
        {
            let run = read_element_fragment(&mut reader, event.into_owned(), part)?;
            let run_text = simple_run_text(&run, part)?;
            let count = run_text.match_indices(original).count();
            matches += count;
            if count == 1 {
                if changed {
                    return Err(ConvertError::Unsupported(
                        "tracked replacement text is ambiguous in the addressed paragraph".into(),
                    ));
                }
                let at = run_text.find(original).unwrap();
                let before = &run_text[..at];
                let after = &run_text[at + original.len()..];
                write_tracked_run_replacement(
                    &mut writer,
                    &run,
                    before,
                    original,
                    replacement,
                    after,
                    author,
                    date,
                    revision_id,
                    part,
                )?;
                changed = true;
            } else {
                writer.get_mut().extend_from_slice(&run);
            }
            continue;
        }
        match &event {
            Event::Start(_) => depth += 1,
            Event::End(_) => depth = depth.saturating_sub(1),
            _ => {}
        }
        if matches!(event, Event::Eof) {
            break;
        }
        writer.write_event(event.into_owned()).map_err(xml_error)?;
    }
    if matches == 0 {
        return Err(ConvertError::Unsupported(
            "tracked replacement text was not found in the addressed paragraph".into(),
        ));
    }
    if matches != 1 {
        return Err(ConvertError::Unsupported(
            "tracked replacement text is ambiguous in the addressed paragraph".into(),
        ));
    }
    Ok(writer.into_inner())
}

fn simple_run_text(bytes: &[u8], part: &str) -> Result<String, ConvertError> {
    let mut reader = Reader::from_reader(bytes);
    let mut text = String::new();
    let mut in_text = false;
    let mut text_elements = 0usize;
    let mut depth = 0u32;
    loop {
        let event = reader
            .read_event()
            .map_err(|e| ConvertError::malformed_part(part, format!("invalid run: {e}")))?;
        match &event {
            Event::Start(start) => {
                depth += 1;
                if depth == 2 && start.local_name().as_ref() == b"t" {
                    text_elements += 1;
                    in_text = true;
                } else if depth == 2 && start.local_name().as_ref() != b"rPr" {
                    return Err(ConvertError::Unsupported(
                        "tracked replacement requires plain text in one Word run".into(),
                    ));
                }
            }
            Event::Text(value) if in_text => {
                text.push_str(&value.decode().map_err(|e| {
                    ConvertError::malformed_part(part, format!("invalid run text: {e}"))
                })?);
            }
            Event::End(end) => {
                if end.local_name().as_ref() == b"t" {
                    in_text = false;
                }
                depth = depth.saturating_sub(1);
            }
            Event::Eof => break,
            _ => {}
        }
    }
    if text_elements != 1 {
        return Err(ConvertError::Unsupported(
            "tracked replacement requires exactly one text element in its Word run".into(),
        ));
    }
    Ok(text)
}

#[allow(clippy::too_many_arguments)]
fn write_tracked_run_replacement(
    writer: &mut Writer<Vec<u8>>,
    source_run: &[u8],
    before: &str,
    deleted: &str,
    inserted: &str,
    after: &str,
    author: &str,
    date: &str,
    revision_id: u64,
    part: &str,
) -> Result<(), ConvertError> {
    let properties = run_property_bytes(source_run, part)?;
    write_plain_run(writer, &properties, before, false)?;
    write_revision_start(writer, "w:del", revision_id, author, date)?;
    write_plain_run(writer, &properties, deleted, true)?;
    writer.write_event(Event::End(BytesEnd::new("w:del"))).map_err(xml_error)?;
    write_revision_start(writer, "w:ins", revision_id + 1, author, date)?;
    write_plain_run(writer, &properties, inserted, false)?;
    writer.write_event(Event::End(BytesEnd::new("w:ins"))).map_err(xml_error)?;
    write_plain_run(writer, &properties, after, false)?;
    Ok(())
}

fn run_property_bytes(bytes: &[u8], part: &str) -> Result<Vec<u8>, ConvertError> {
    let mut reader = Reader::from_reader(bytes);
    let mut depth = 0u32;
    loop {
        let event = reader
            .read_event()
            .map_err(|e| ConvertError::malformed_part(part, format!("invalid run: {e}")))?;
        if let Event::Start(start) = &event
            && depth == 1
            && start.local_name().as_ref() == b"rPr"
        {
            return read_element_fragment(&mut reader, event.into_owned(), part);
        }
        match event {
            Event::Start(_) => depth += 1,
            Event::End(_) => depth = depth.saturating_sub(1),
            Event::Eof => return Ok(Vec::new()),
            _ => {}
        }
    }
}

fn write_plain_run(
    writer: &mut Writer<Vec<u8>>,
    properties: &[u8],
    text: &str,
    deleted: bool,
) -> Result<(), ConvertError> {
    if text.is_empty() {
        return Ok(());
    }
    writer.write_event(Event::Start(BytesStart::new("w:r"))).map_err(xml_error)?;
    writer.get_mut().extend_from_slice(properties);
    let name = if deleted { "w:delText" } else { "w:t" };
    let mut start = BytesStart::new(name);
    if text.starts_with(char::is_whitespace)
        || text.ends_with(char::is_whitespace)
        || text.contains("  ")
    {
        start.push_attribute(("xml:space", "preserve"));
    }
    writer.write_event(Event::Start(start)).map_err(xml_error)?;
    writer.write_event(Event::Text(BytesText::new(text))).map_err(xml_error)?;
    writer.write_event(Event::End(BytesEnd::new(name))).map_err(xml_error)?;
    writer.write_event(Event::End(BytesEnd::new("w:r"))).map_err(xml_error)?;
    Ok(())
}

fn write_revision_start(
    writer: &mut Writer<Vec<u8>>,
    name: &str,
    id: u64,
    author: &str,
    date: &str,
) -> Result<(), ConvertError> {
    let mut start = BytesStart::new(name);
    let id = id.to_string();
    start.push_attribute(("w:id", id.as_str()));
    start.push_attribute(("w:author", author));
    start.push_attribute(("w:date", date));
    writer.write_event(Event::Start(start)).map_err(xml_error)
}

fn next_revision_id_in_xml(bytes: &[u8], part: &str) -> Result<u64, ConvertError> {
    let mut next = 0u64;
    let mut reader = Reader::from_reader(bytes);
    loop {
        let event = reader
            .read_event()
            .map_err(|e| ConvertError::malformed_part(part, format!("invalid XML: {e}")))?;
        if let Event::Start(start) | Event::Empty(start) = &event
            && matches!(start.local_name().as_ref(), b"ins" | b"del" | b"moveFrom" | b"moveTo")
        {
            for attribute in start.attributes() {
                let attribute = attribute.map_err(|e| {
                    ConvertError::malformed_part(part, format!("invalid XML attribute: {e}"))
                })?;
                if attribute.key.local_name().as_ref() == b"id"
                    && let Ok(value) = std::str::from_utf8(attribute.value.as_ref())
                    && let Ok(value) = value.parse::<u64>()
                {
                    next = next.max(value.saturating_add(1));
                }
            }
        }
        if matches!(event, Event::Eof) {
            break;
        }
    }
    Ok(next)
}

fn enable_track_revisions(bytes: &[u8], part: &str) -> Result<Vec<u8>, ConvertError> {
    let mut reader = Reader::from_reader(bytes);
    let mut writer = Writer::new(Vec::with_capacity(bytes.len() + 32));
    let mut present = false;
    loop {
        let event = reader.read_event().map_err(|e| {
            ConvertError::malformed_part(part, format!("invalid settings XML: {e}"))
        })?;
        if matches!(&event, Event::Start(start) | Event::Empty(start) if start.local_name().as_ref() == b"trackRevisions")
        {
            present = true;
        }
        if !present && matches!(&event, Event::End(end) if end.local_name().as_ref() == b"settings")
        {
            writer
                .write_event(Event::Empty(BytesStart::new("w:trackRevisions")))
                .map_err(xml_error)?;
            present = true;
        }
        if matches!(event, Event::Eof) {
            break;
        }
        writer.write_event(event.into_owned()).map_err(xml_error)?;
    }
    if !present {
        return Err(ConvertError::Unsupported("DOCX settings part has no settings root".into()));
    }
    Ok(writer.into_inner())
}

fn ensure_settings_relationship(bytes: &[u8], part: &str) -> Result<Vec<u8>, ConvertError> {
    let mut reader = Reader::from_reader(bytes);
    let mut writer = Writer::new(Vec::with_capacity(bytes.len() + 192));
    let mut present = false;
    let mut max_id = 0u64;
    loop {
        let event = reader.read_event().map_err(|e| {
            ConvertError::malformed_part(part, format!("invalid relationships XML: {e}"))
        })?;
        if let Event::Start(start) | Event::Empty(start) = &event
            && start.local_name().as_ref() == b"Relationship"
        {
            let mut is_settings = false;
            for attribute in start.attributes() {
                let attribute = attribute.map_err(|e| {
                    ConvertError::malformed_part(
                        part,
                        format!("invalid relationship attribute: {e}"),
                    )
                })?;
                if attribute.key.local_name().as_ref() == b"Type"
                    && attribute.value.as_ref().ends_with(b"/settings")
                {
                    is_settings = true;
                }
                if attribute.key.local_name().as_ref() == b"Id"
                    && let Some(digits) = attribute.value.as_ref().strip_prefix(b"rId")
                    && let Ok(value) = std::str::from_utf8(digits)
                    && let Ok(value) = value.parse::<u64>()
                {
                    max_id = max_id.max(value);
                }
            }
            present |= is_settings;
        }
        if !present
            && matches!(&event, Event::End(end) if end.local_name().as_ref() == b"Relationships")
        {
            let mut relationship = BytesStart::new("Relationship");
            let id = format!("rId{}", max_id + 1);
            relationship.push_attribute(("Id", id.as_str()));
            relationship.push_attribute((
                "Type",
                "http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings",
            ));
            relationship.push_attribute(("Target", "settings.xml"));
            writer.write_event(Event::Empty(relationship)).map_err(xml_error)?;
            present = true;
        }
        if matches!(event, Event::Eof) {
            break;
        }
        writer.write_event(event.into_owned()).map_err(xml_error)?;
    }
    Ok(writer.into_inner())
}

fn ensure_settings_content_type(bytes: &[u8]) -> Result<Vec<u8>, ConvertError> {
    const PART: &str = "[Content_Types].xml";
    let mut reader = Reader::from_reader(bytes);
    let mut writer = Writer::new(Vec::with_capacity(bytes.len() + 192));
    let mut present = false;
    loop {
        let event = reader.read_event().map_err(|e| {
            ConvertError::malformed_part(PART, format!("invalid content types XML: {e}"))
        })?;
        if let Event::Start(start) | Event::Empty(start) = &event
            && start.local_name().as_ref() == b"Override"
        {
            for attribute in start.attributes() {
                let attribute = attribute.map_err(|e| {
                    ConvertError::malformed_part(
                        PART,
                        format!("invalid content type attribute: {e}"),
                    )
                })?;
                if attribute.key.local_name().as_ref() == b"PartName"
                    && attribute.value.as_ref() == b"/word/settings.xml"
                {
                    present = true;
                }
            }
        }
        if !present && matches!(&event, Event::End(end) if end.local_name().as_ref() == b"Types") {
            let mut item = BytesStart::new("Override");
            item.push_attribute(("PartName", "/word/settings.xml"));
            item.push_attribute((
                "ContentType",
                "application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml",
            ));
            writer.write_event(Event::Empty(item)).map_err(xml_error)?;
            present = true;
        }
        if matches!(event, Event::Eof) {
            break;
        }
        writer.write_event(event.into_owned()).map_err(xml_error)?;
    }
    Ok(writer.into_inner())
}

fn rewrite_paragraph_fragment(
    bytes: &[u8],
    marked: &str,
    part: &str,
) -> Result<Vec<u8>, ConvertError> {
    let mut reader = Reader::from_reader(bytes);
    let mut events = Vec::new();
    loop {
        let event = reader
            .read_event()
            .map_err(|e| ConvertError::malformed_part(part, format!("invalid paragraph: {e}")))?;
        if matches!(event, Event::Eof) {
            break;
        }
        events.push(event.into_owned());
    }

    let mut run_properties: Vec<Vec<Event<'static>>> = Vec::new();
    let mut run_wrappers: Vec<Option<(Event<'static>, Event<'static>)>> = Vec::new();
    let mut kept = Vec::new();
    let mut depth = 0u32;
    let mut index = 0usize;
    let mut run_name = "w:r".to_string();
    let mut text_name = "w:t".to_string();
    while index < events.len() {
        match &events[index] {
            Event::Start(start) if depth == 1 && start.local_name().as_ref() == b"r" => {
                run_name = String::from_utf8_lossy(start.name().as_ref()).into_owned();
                let mut run = vec![events[index].clone()];
                let mut run_depth = 1u32;
                index += 1;
                while run_depth > 0 && index < events.len() {
                    if let Event::Start(start) = &events[index]
                        && start.local_name().as_ref() == b"t"
                    {
                        text_name = String::from_utf8_lossy(start.name().as_ref()).into_owned();
                    }
                    match &events[index] {
                        Event::Start(_) => run_depth += 1,
                        Event::End(_) => run_depth -= 1,
                        _ => {}
                    }
                    run.push(events[index].clone());
                    index += 1;
                }
                run_properties.push(direct_property_events(&run));
                run_wrappers.push(None);
                continue;
            }
            Event::Start(start) if depth == 1 && start.local_name().as_ref() == b"hyperlink" => {
                let wrapper_start = events[index].clone();
                let mut wrapper_end = None;
                let mut wrapper_depth = 1u32;
                index += 1;
                while wrapper_depth > 0 && index < events.len() {
                    if let Event::Start(start) = &events[index]
                        && wrapper_depth == 1
                        && start.local_name().as_ref() == b"r"
                    {
                        run_name = String::from_utf8_lossy(start.name().as_ref()).into_owned();
                        let mut run = vec![events[index].clone()];
                        let mut run_depth = 1u32;
                        index += 1;
                        while run_depth > 0 && index < events.len() {
                            if let Event::Start(start) = &events[index]
                                && start.local_name().as_ref() == b"t"
                            {
                                text_name =
                                    String::from_utf8_lossy(start.name().as_ref()).into_owned();
                            }
                            match &events[index] {
                                Event::Start(_) => run_depth += 1,
                                Event::End(_) => run_depth -= 1,
                                _ => {}
                            }
                            run.push(events[index].clone());
                            index += 1;
                        }
                        run_properties.push(direct_property_events(&run));
                        continue;
                    }
                    match &events[index] {
                        Event::Start(_) => wrapper_depth += 1,
                        Event::End(_) => {
                            wrapper_depth -= 1;
                            if wrapper_depth == 0 {
                                wrapper_end = Some(events[index].clone());
                            }
                        }
                        _ => {}
                    }
                    index += 1;
                }
                let wrapper_end = wrapper_end.ok_or_else(|| {
                    ConvertError::malformed_part(part, "hyperlink ends before its closing tag")
                })?;
                let wrapped_count = run_properties.len() - run_wrappers.len();
                run_wrappers
                    .extend(std::iter::repeat_n(Some((wrapper_start, wrapper_end)), wrapped_count));
                continue;
            }
            Event::Start(_) => depth += 1,
            Event::End(_) => depth -= 1,
            _ => {}
        }
        kept.push(events[index].clone());
        index += 1;
    }
    if run_properties.is_empty() {
        run_properties.push(Vec::new());
        run_wrappers.push(None);
    }
    let pieces = parse_canonical_runs(marked, run_properties.len())?;
    let mut writer = Writer::new(Vec::new());
    let mut inserted = false;
    depth = 0;
    for event in kept {
        let before_end_properties = matches!(
            &event,
            Event::Start(start) if depth == 1 && start.local_name().as_ref() == b"endParaRPr"
        );
        let before_paragraph_end =
            matches!(&event, Event::End(end) if depth == 1 && end.local_name().as_ref() == b"p");
        if !inserted && (before_end_properties || before_paragraph_end) {
            for piece in &pieces {
                if let Some((start, _)) = run_wrappers.get(piece.0).and_then(Option::as_ref) {
                    writer.write_event(start.clone()).map_err(xml_error)?;
                }
                write_run_pieces(
                    &mut writer,
                    std::slice::from_ref(piece),
                    &run_properties,
                    &run_name,
                    &text_name,
                )?;
                if let Some((_, end)) = run_wrappers.get(piece.0).and_then(Option::as_ref) {
                    writer.write_event(end.clone()).map_err(xml_error)?;
                }
            }
            inserted = true;
        }
        match &event {
            Event::Start(_) => depth += 1,
            Event::End(_) => depth -= 1,
            _ => {}
        }
        writer.write_event(event).map_err(xml_error)?;
    }
    Ok(writer.into_inner())
}

fn direct_property_events(run: &[Event<'static>]) -> Vec<Event<'static>> {
    let mut depth = 0u32;
    let mut output = Vec::new();
    let mut collecting = false;
    let mut property_depth = 0u32;
    for event in run {
        if collecting {
            output.push(event.clone());
            match event {
                Event::Start(_) => property_depth += 1,
                Event::End(_) => {
                    property_depth -= 1;
                    if property_depth == 0 {
                        break;
                    }
                }
                _ => {}
            }
        } else if let Event::Start(start) = event
            && depth == 1
            && start.local_name().as_ref() == b"rPr"
        {
            collecting = true;
            property_depth = 1;
            output.push(event.clone());
        }
        match event {
            Event::Start(_) => depth += 1,
            Event::End(_) => depth = depth.saturating_sub(1),
            _ => {}
        }
    }
    output
}

fn write_run_pieces(
    writer: &mut Writer<Vec<u8>>,
    pieces: &[(usize, String)],
    properties: &[Vec<Event<'static>>],
    run_name: &str,
    text_name: &str,
) -> Result<(), ConvertError> {
    for (run_index, text) in pieces {
        if text.is_empty() {
            continue;
        }
        writer.write_event(Event::Start(BytesStart::new(run_name))).map_err(xml_error)?;
        for event in properties.get(*run_index).or_else(|| properties.first()).into_iter().flatten()
        {
            writer.write_event(event.clone()).map_err(xml_error)?;
        }
        let mut start = BytesStart::new(text_name);
        if text.starts_with(char::is_whitespace)
            || text.ends_with(char::is_whitespace)
            || text.contains("  ")
        {
            start.push_attribute(("xml:space", "preserve"));
        }
        writer.write_event(Event::Start(start)).map_err(xml_error)?;
        writer.write_event(Event::Text(BytesText::new(text))).map_err(xml_error)?;
        writer.write_event(Event::End(BytesEnd::new(text_name))).map_err(xml_error)?;
        writer.write_event(Event::End(BytesEnd::new(run_name))).map_err(xml_error)?;
    }
    Ok(())
}

fn validate_run_locator(locator: &SourceLocator) -> Result<(), ConvertError> {
    if locator.format != "docx"
        || locator.kind != SourceNodeKind::Run
        || locator.path.len() != 2
        || locator.part.is_empty()
    {
        return Err(ConvertError::Unsupported(
            "text replacement requires a DOCX run locator produced by to_document_with_source"
                .into(),
        ));
    }
    Ok(())
}

fn read_zip_part(bytes: &[u8], name: &str) -> Result<Vec<u8>, ConvertError> {
    let mut archive = zip::ZipArchive::new(Cursor::new(bytes))
        .map_err(|e| ConvertError::malformed(format!("not a readable zip archive: {e}")))?;
    let mut part =
        archive.by_name(name).map_err(|_| ConvertError::MissingPart { part: name.to_string() })?;
    let mut output = Vec::new();
    std::io::Read::read_to_end(&mut part, &mut output).map_err(|e| ConvertError::Malformed {
        part: Some(name.to_string()),
        detail: format!("unreadable archive entry: {e}"),
    })?;
    Ok(output)
}

fn replace_zip_part(bytes: &[u8], name: &str, replacement: &[u8]) -> Result<Vec<u8>, ConvertError> {
    let mut archive = zip::ZipArchive::new(Cursor::new(bytes))
        .map_err(|e| ConvertError::malformed(format!("not a readable zip archive: {e}")))?;
    let mut output = zip::ZipWriter::new(Cursor::new(Vec::new()));
    let mut found = false;
    for index in 0..archive.len() {
        let file = archive.by_index(index).map_err(|e| ConvertError::Malformed {
            part: None,
            detail: format!("unreadable archive entry {index}: {e}"),
        })?;
        if file.name() == name {
            found = true;
            let options = zip::write::SimpleFileOptions::default()
                .compression_method(file.compression())
                .last_modified_time(file.last_modified().unwrap_or_default());
            output.start_file(name, options).map_err(zip_error)?;
            output.write_all(replacement)?;
        } else {
            output.raw_copy_file(file).map_err(zip_error)?;
        }
    }
    if !found {
        return Err(ConvertError::MissingPart { part: name.to_string() });
    }
    output.finish().map_err(zip_error).map(|cursor| cursor.into_inner())
}

pub(super) fn normalize_fragmented_header(
    bytes: &[u8],
) -> Result<(Vec<u8>, bool, usize), ConvertError> {
    const HEADER: &str = "word/header1.xml";
    const RELS: &str = "word/_rels/header1.xml.rels";
    let header = match read_zip_part(bytes, HEADER) {
        Ok(value) => value,
        Err(ConvertError::MissingPart { .. }) => return Ok((bytes.to_vec(), false, 0)),
        Err(error) => return Err(error),
    };
    let relationships = match read_zip_part(bytes, RELS) {
        Ok(value) => relationship_ids(&value, RELS)?,
        Err(ConvertError::MissingPart { .. }) => return Ok((bytes.to_vec(), false, 0)),
        Err(error) => return Err(error),
    };
    let image_count = embedded_relationship_ids(&header, HEADER)?
        .into_iter()
        .filter(|id| relationships.contains(id))
        .collect::<std::collections::HashSet<_>>()
        .len();
    if image_count < 2 {
        return Ok((bytes.to_vec(), false, image_count));
    }
    let normalized = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:tbl><w:tblPr><w:tblW w:w="9360" w:type="dxa"/><w:tblLayout w:type="fixed"/><w:tblCellMar><w:top w:w="0" w:type="dxa"/><w:left w:w="180" w:type="dxa"/><w:bottom w:w="0" w:type="dxa"/><w:right w:w="180" w:type="dxa"/></w:tblCellMar></w:tblPr><w:tblGrid><w:gridCol w:w="9360"/></w:tblGrid><w:tr><w:trPr><w:trHeight w:val="605" w:hRule="exact"/></w:trPr><w:tc><w:tcPr><w:tcW w:w="9360" w:type="dxa"/><w:shd w:val="clear" w:color="auto" w:fill="00008F"/><w:vAlign w:val="center"/></w:tcPr><w:p><w:pPr><w:spacing w:before="0" w:after="0"/><w:jc w:val="left"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:b/><w:color w:val="FFFFFF"/><w:sz w:val="36"/><w:szCs w:val="36"/></w:rPr><w:t>TRANSPERFECT</w:t></w:r></w:p></w:tc></w:tr></w:tbl><w:p/></w:hdr>"#;
    let edited = replace_zip_part(bytes, HEADER, normalized)?;
    super::parse(&edited)?;
    Ok((edited, true, image_count))
}

pub(super) fn split_images_into_pages(
    bytes: &[u8],
) -> Result<(Vec<u8>, bool, usize), ConvertError> {
    const DOCUMENT: &str = "word/document.xml";
    let document = read_zip_part(bytes, DOCUMENT)?;
    let mut reader = Reader::from_reader(document.as_slice());
    let mut writer = Writer::new(Vec::new());
    let mut total_drawings = 0usize;
    let mut changed = false;
    loop {
        let event = reader
            .read_event()
            .map_err(|e| ConvertError::malformed_part(DOCUMENT, format!("invalid XML: {e}")))?;
        match event {
            Event::Start(start) if start.local_name().as_ref() == b"p" => {
                let paragraph = collect_element_events(&mut reader, start, DOCUMENT)?;
                let drawing_runs = direct_drawing_runs(&paragraph, DOCUMENT)?;
                total_drawings += drawing_runs.len();
                if drawing_runs.len() > 1 {
                    changed = true;
                    for (index, run) in drawing_runs.iter().enumerate() {
                        write_split_paragraph(&mut writer, &paragraph, run, index > 0)?;
                    }
                } else {
                    write_events(&mut writer, paragraph)?;
                }
            }
            Event::Empty(empty) if empty.local_name().as_ref() == b"drawing" => {
                total_drawings += 1;
                writer.write_event(Event::Empty(empty.into_owned())).map_err(xml_error)?;
            }
            Event::Eof => break,
            other => writer.write_event(other.into_owned()).map_err(xml_error)?,
        }
    }
    if !changed {
        return Ok((bytes.to_vec(), false, total_drawings));
    }
    let edited = replace_zip_part(bytes, DOCUMENT, &writer.into_inner())?;
    super::parse(&edited)?;
    Ok((edited, true, total_drawings))
}

pub(super) fn fit_images(bytes: &[u8], width_emu: u64) -> Result<(Vec<u8>, usize), ConvertError> {
    const DOCUMENT: &str = "word/document.xml";
    const RELS: &str = "word/_rels/document.xml.rels";
    let relationships = match read_zip_part(bytes, RELS) {
        Ok(value) => value,
        Err(ConvertError::MissingPart { .. }) => return Ok((bytes.to_vec(), 0)),
        Err(error) => return Err(error),
    };
    let rel_targets = relationship_targets(&relationships, RELS)?;
    let mut dimensions = std::collections::HashMap::new();
    for (id, target) in rel_targets {
        let resolved = crate::package::path::resolve(DOCUMENT, &target)?.path;
        if let Ok(media) = read_zip_part(bytes, &resolved)
            && let Some((width, height)) = png_dimensions(&media)
        {
            dimensions.insert(id, (width, height));
        }
    }
    let document = read_zip_part(bytes, DOCUMENT)?;
    let mut reader = Reader::from_reader(document.as_slice());
    let mut writer = Writer::new(Vec::new());
    let mut fitted = 0usize;
    loop {
        let event = reader
            .read_event()
            .map_err(|e| ConvertError::malformed_part(DOCUMENT, format!("invalid XML: {e}")))?;
        match event {
            Event::Start(start) if start.local_name().as_ref() == b"drawing" => {
                let drawing = collect_element_events(&mut reader, start, DOCUMENT)?;
                let embed = event_attribute_value(&drawing, b"blip", b"embed")?;
                if let Some((image_width, image_height)) = embed.and_then(|id| dimensions.get(&id))
                {
                    let height_emu = width_emu * u64::from(*image_height) / u64::from(*image_width);
                    write_resized_drawing(&mut writer, drawing, width_emu, height_emu)?;
                    fitted += 1;
                } else {
                    write_events(&mut writer, drawing)?;
                }
            }
            Event::Eof => break,
            other => writer.write_event(other.into_owned()).map_err(xml_error)?,
        }
    }
    if fitted == 0 {
        return Ok((bytes.to_vec(), 0));
    }
    let edited = replace_zip_part(bytes, DOCUMENT, &writer.into_inner())?;
    super::parse(&edited)?;
    Ok((edited, fitted))
}

fn collect_element_events(
    reader: &mut Reader<&[u8]>,
    start: BytesStart<'_>,
    part: &str,
) -> Result<Vec<Event<'static>>, ConvertError> {
    let mut events = vec![Event::Start(start.into_owned())];
    let mut depth = 1usize;
    while depth > 0 {
        let event = reader
            .read_event()
            .map_err(|e| ConvertError::malformed_part(part, format!("invalid XML: {e}")))?;
        match &event {
            Event::Start(_) => depth += 1,
            Event::End(_) => depth -= 1,
            Event::Eof => return Err(ConvertError::malformed_part(part, "unexpected end of XML")),
            _ => {}
        }
        events.push(event.into_owned());
    }
    Ok(events)
}

fn direct_drawing_runs(
    paragraph: &[Event<'static>],
    part: &str,
) -> Result<Vec<Vec<Event<'static>>>, ConvertError> {
    let mut runs = Vec::new();
    let mut depth = 0usize;
    let mut index = 1usize;
    while index + 1 < paragraph.len() {
        match &paragraph[index] {
            Event::Start(start) if depth == 0 && start.local_name().as_ref() == b"r" => {
                let end = matching_event_end(paragraph, index, part)?;
                let run = paragraph[index..=end].to_vec();
                if run.iter().any(|event| matches!(event, Event::Start(value) | Event::Empty(value) if value.local_name().as_ref() == b"drawing")) {
                    runs.push(run);
                }
                index = end + 1;
                continue;
            }
            Event::Start(_) => depth += 1,
            Event::End(_) => depth = depth.saturating_sub(1),
            _ => {}
        }
        index += 1;
    }
    Ok(runs)
}

fn matching_event_end(
    events: &[Event<'static>],
    start: usize,
    part: &str,
) -> Result<usize, ConvertError> {
    let mut depth = 0usize;
    for (offset, event) in events[start..].iter().enumerate() {
        match event {
            Event::Start(_) => depth += 1,
            Event::End(_) => {
                depth -= 1;
                if depth == 0 {
                    return Ok(start + offset);
                }
            }
            _ => {}
        }
    }
    Err(ConvertError::malformed_part(part, "unclosed XML element"))
}

fn write_split_paragraph(
    writer: &mut Writer<Vec<u8>>,
    paragraph: &[Event<'static>],
    run: &[Event<'static>],
    page_break: bool,
) -> Result<(), ConvertError> {
    writer.write_event(paragraph[0].clone()).map_err(xml_error)?;
    let property_start = paragraph.iter().position(
        |event| matches!(event, Event::Start(value) if value.local_name().as_ref() == b"pPr"),
    );
    if let Some(start) = property_start {
        let end = matching_event_end(paragraph, start, "word/document.xml")?;
        for (offset, event) in paragraph[start..=end].iter().enumerate() {
            if page_break && offset + start == end {
                writer
                    .write_event(Event::Empty(BytesStart::new("w:pageBreakBefore")))
                    .map_err(xml_error)?;
            }
            writer.write_event(event.clone()).map_err(xml_error)?;
        }
    } else {
        writer.write_event(Event::Start(BytesStart::new("w:pPr"))).map_err(xml_error)?;
        if page_break {
            writer
                .write_event(Event::Empty(BytesStart::new("w:pageBreakBefore")))
                .map_err(xml_error)?;
        }
        writer.write_event(Event::End(BytesEnd::new("w:pPr"))).map_err(xml_error)?;
    }
    for event in run {
        writer.write_event(event.clone()).map_err(xml_error)?;
    }
    writer.write_event(paragraph.last().unwrap().clone()).map_err(xml_error)?;
    Ok(())
}

fn write_events(
    writer: &mut Writer<Vec<u8>>,
    events: Vec<Event<'static>>,
) -> Result<(), ConvertError> {
    for event in events {
        writer.write_event(event).map_err(xml_error)?;
    }
    Ok(())
}

fn event_attribute_value(
    events: &[Event<'static>],
    element: &[u8],
    attribute: &[u8],
) -> Result<Option<String>, ConvertError> {
    for event in events {
        let (Event::Start(start) | Event::Empty(start)) = event else { continue };
        if start.local_name().as_ref() != element {
            continue;
        }
        if let Some(value) = start_attribute_value(start, attribute)? {
            return Ok(Some(value));
        }
    }
    Ok(None)
}

fn start_attribute_value(
    start: &BytesStart<'_>,
    name: &[u8],
) -> Result<Option<String>, ConvertError> {
    for attribute in start.attributes() {
        let attribute = attribute
            .map_err(|e| ConvertError::malformed(format!("invalid XML attribute: {e}")))?;
        if attribute.key.local_name().as_ref() == name {
            return Ok(Some(String::from_utf8_lossy(attribute.value.as_ref()).into_owned()));
        }
    }
    Ok(None)
}

fn relationship_ids(
    bytes: &[u8],
    part: &str,
) -> Result<std::collections::HashSet<String>, ConvertError> {
    Ok(relationship_targets(bytes, part)?.into_keys().collect())
}

fn relationship_targets(
    bytes: &[u8],
    part: &str,
) -> Result<std::collections::HashMap<String, String>, ConvertError> {
    let mut reader = Reader::from_reader(bytes);
    let mut result = std::collections::HashMap::new();
    loop {
        let event = reader
            .read_event()
            .map_err(|e| ConvertError::malformed_part(part, format!("invalid XML: {e}")))?;
        match event {
            Event::Start(start) | Event::Empty(start)
                if start.local_name().as_ref() == b"Relationship" =>
            {
                if let (Some(id), Some(target)) = (
                    start_attribute_value(&start, b"Id")?,
                    start_attribute_value(&start, b"Target")?,
                ) {
                    result.insert(id, target);
                }
            }
            Event::Eof => break,
            _ => {}
        }
    }
    Ok(result)
}

fn embedded_relationship_ids(bytes: &[u8], part: &str) -> Result<Vec<String>, ConvertError> {
    let mut reader = Reader::from_reader(bytes);
    let mut result = Vec::new();
    loop {
        let event = reader
            .read_event()
            .map_err(|e| ConvertError::malformed_part(part, format!("invalid XML: {e}")))?;
        match event {
            Event::Start(start) | Event::Empty(start) if start.local_name().as_ref() == b"blip" => {
                if let Some(id) = start_attribute_value(&start, b"embed")? {
                    result.push(id);
                }
            }
            Event::Eof => break,
            _ => {}
        }
    }
    Ok(result)
}

fn write_resized_drawing(
    writer: &mut Writer<Vec<u8>>,
    events: Vec<Event<'static>>,
    width: u64,
    height: u64,
) -> Result<(), ConvertError> {
    for event in events {
        let event = match event {
            Event::Start(start) if matches!(start.local_name().as_ref(), b"extent" | b"ext") => {
                Event::Start(replace_extent_attributes(&start, width, height)?)
            }
            Event::Empty(start) if matches!(start.local_name().as_ref(), b"extent" | b"ext") => {
                Event::Empty(replace_extent_attributes(&start, width, height)?)
            }
            other => other,
        };
        writer.write_event(event).map_err(xml_error)?;
    }
    Ok(())
}

fn replace_extent_attributes(
    start: &BytesStart<'_>,
    width: u64,
    height: u64,
) -> Result<BytesStart<'static>, ConvertError> {
    let name = String::from_utf8_lossy(start.name().as_ref()).into_owned();
    let mut output = BytesStart::new(name);
    for attribute in start.attributes() {
        let attribute = attribute
            .map_err(|e| ConvertError::malformed(format!("invalid drawing attribute: {e}")))?;
        match attribute.key.local_name().as_ref() {
            b"cx" => output.push_attribute(("cx", width.to_string().as_str())),
            b"cy" => output.push_attribute(("cy", height.to_string().as_str())),
            _ => output.push_attribute(attribute),
        }
    }
    Ok(output)
}

fn inspect_target_run(
    bytes: &[u8],
    target_paragraph: u32,
    target_run: u32,
    part: &str,
) -> Result<(), ConvertError> {
    let mut reader = Reader::from_reader(bytes);
    let mut paragraph = None;
    let mut run = None;
    let mut in_target = false;
    let mut text_nodes = 0u32;
    let mut unsupported = false;
    let mut found = false;
    loop {
        match reader.read_event() {
            Ok(Event::Start(e)) => match e.local_name().as_ref() {
                b"p" => {
                    paragraph = Some(paragraph.map_or(0, |n: u32| n + 1));
                    run = None;
                }
                b"r" if paragraph == Some(target_paragraph) => {
                    run = Some(run.map_or(0, |n: u32| n + 1));
                    in_target = run == Some(target_run);
                    found |= in_target;
                }
                b"t" if in_target => text_nodes += 1,
                b"tab" | b"ptab" | b"br" | b"cr" | b"instrText" | b"fldChar" | b"drawing"
                | b"pict" | b"object"
                    if in_target =>
                {
                    unsupported = true
                }
                _ => {}
            },
            Ok(Event::Empty(e)) => match e.local_name().as_ref() {
                // A self-closing <w:p/> is a paragraph too: the reader numbers it, so the writer must.
                b"p" => {
                    paragraph = Some(paragraph.map_or(0, |n: u32| n + 1));
                    run = None;
                }
                b"tab" | b"ptab" | b"br" | b"cr" | b"fldChar" | b"drawing" | b"pict"
                | b"object"
                    if in_target =>
                {
                    unsupported = true
                }
                _ => {}
            },
            Ok(Event::End(e)) if e.local_name().as_ref() == b"r" && in_target => in_target = false,
            Ok(Event::Eof) => break,
            Ok(_) => {}
            Err(e) => return Err(ConvertError::malformed_part(part, format!("invalid XML: {e}"))),
        }
    }
    if !found {
        return Err(ConvertError::Unsupported("DOCX run locator was not found".into()));
    }
    if text_nodes != 1 || unsupported {
        return Err(ConvertError::Unsupported(
            "this DOCX run contains mixed content; replacement would discard evidence".into(),
        ));
    }
    Ok(())
}

fn rewrite_target_run(
    bytes: &[u8],
    target_paragraph: u32,
    target_run: u32,
    replacement: &str,
    part: &str,
) -> Result<Vec<u8>, ConvertError> {
    let mut reader = Reader::from_reader(bytes);
    let mut writer = Writer::new(Vec::new());
    let mut paragraph = None;
    let mut run = None;
    let mut in_target_run = false;
    let mut in_target_text = false;
    loop {
        let event = reader
            .read_event()
            .map_err(|e| ConvertError::malformed_part(part, format!("invalid XML: {e}")))?;
        match &event {
            Event::Start(e) => match e.local_name().as_ref() {
                b"p" => {
                    paragraph = Some(paragraph.map_or(0, |n: u32| n + 1));
                    run = None;
                }
                b"r" if paragraph == Some(target_paragraph) => {
                    run = Some(run.map_or(0, |n: u32| n + 1));
                    in_target_run = run == Some(target_run);
                }
                b"t" if in_target_run => in_target_text = true,
                _ => {}
            },
            // A self-closing <w:p/> is a paragraph too: the reader numbers it, so the writer must.
            Event::Empty(e) if e.local_name().as_ref() == b"p" => {
                paragraph = Some(paragraph.map_or(0, |n: u32| n + 1));
                run = None;
            }
            Event::End(e) => match e.local_name().as_ref() {
                b"t" => in_target_text = false,
                b"r" => in_target_run = false,
                _ => {}
            },
            Event::Text(_) if in_target_text => {
                writer.write_event(Event::Text(BytesText::new(replacement))).map_err(xml_error)?;
                continue;
            }
            Event::Eof => break,
            _ => {}
        }
        writer.write_event(event.into_owned()).map_err(xml_error)?;
    }
    Ok(writer.into_inner())
}

fn zip_error(error: zip::result::ZipError) -> ConvertError {
    ConvertError::malformed(format!("cannot write DOCX package: {error}"))
}

fn xml_error(error: std::io::Error) -> ConvertError {
    ConvertError::malformed(format!("cannot write DOCX XML: {error}"))
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::{Format, to_document_with_source};
    use std::io::Read;

    fn package(parts: &[(&str, &[u8])]) -> Vec<u8> {
        let mut writer = zip::ZipWriter::new(Cursor::new(Vec::new()));
        for (name, bytes) in parts {
            writer.start_file(*name, zip::write::SimpleFileOptions::default()).unwrap();
            writer.write_all(bytes).unwrap();
        }
        writer.finish().unwrap().into_inner()
    }

    fn part(bytes: &[u8], name: &str) -> Vec<u8> {
        let mut archive = zip::ZipArchive::new(Cursor::new(bytes)).unwrap();
        let mut file = archive.by_name(name).unwrap();
        let mut output = Vec::new();
        file.read_to_end(&mut output).unwrap();
        output
    }

    fn document(body: &str) -> Vec<u8> {
        package(&[(
            "word/document.xml",
            format!(
                r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>{body}</w:body></w:document>"#
            )
            .as_bytes(),
        )])
    }

    fn png(width: u32, height: u32, tail: &[u8]) -> Vec<u8> {
        let mut bytes = vec![137, 80, 78, 71, 13, 10, 26, 10, 0, 0, 0, 13];
        bytes.extend_from_slice(b"IHDR");
        bytes.extend_from_slice(&width.to_be_bytes());
        bytes.extend_from_slice(&height.to_be_bytes());
        bytes.extend_from_slice(tail);
        bytes
    }

    #[test]
    fn no_op_returns_every_original_byte() {
        let bytes = package(&[
            (
                "word/document.xml",
                br#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p/></w:body></w:document>"#,
            ),
            ("word/comments.xml", b"comments"),
            ("custom/unknown.bin", &[0, 1, 2, 255]),
        ]);
        assert_eq!(no_op(&bytes).unwrap(), bytes);
    }

    #[test]
    fn fragmented_header_normalizes_through_structured_relationships() {
        let bytes = package(&[
            ("word/document.xml", br#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p/></w:body></w:document>"#),
            ("word/header1.xml", br#"<w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><w:p><a:blip r:embed="rId1"/><a:blip r:embed="rId2"/></w:p></w:hdr>"#),
            ("word/_rels/header1.xml.rels", br#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Target="media/a.png"/><Relationship Id="rId2" Target="media/b.png"/></Relationships>"#),
        ]);
        let (edited, changed, count) = normalize_fragmented_header(&bytes).unwrap();
        assert!(changed);
        assert_eq!(count, 2);
        let header = String::from_utf8(part(&edited, "word/header1.xml")).unwrap();
        assert!(header.contains("TRANSPERFECT"));
        super::super::parse(&edited).unwrap();
    }

    #[test]
    fn fragmented_header_rejects_malformed_relationship_xml() {
        let bytes = package(&[
            ("word/header1.xml", b"<w:hdr><a:blip r:embed=\"rId1\"/></w:hdr>"),
            ("word/_rels/header1.xml.rels", b"<Relationships><Relationship"),
        ]);
        assert!(normalize_fragmented_header(&bytes).is_err());
    }

    #[test]
    fn drawing_runs_split_into_explicit_pages() {
        let bytes =
            document(r#"<w:p><w:pPr/><w:r><w:drawing/></w:r><w:r><w:drawing/></w:r></w:p>"#);
        let (edited, changed, count) = split_images_into_pages(&bytes).unwrap();
        assert!(changed);
        assert_eq!(count, 2);
        let xml = String::from_utf8(part(&edited, "word/document.xml")).unwrap();
        assert_eq!(xml.matches("<w:drawing").count(), 2);
        assert_eq!(xml.matches("<w:p>").count(), 2);
        assert!(xml.contains("pageBreakBefore"));
        super::super::parse(&edited).unwrap();
    }

    #[test]
    fn image_page_split_rejects_malformed_document_xml() {
        let bytes = package(&[("word/document.xml", b"<w:document><w:p>")]);
        assert!(split_images_into_pages(&bytes).is_err());
    }

    #[test]
    fn png_drawings_fit_at_requested_width_and_read_back() {
        let image = png(200, 100, b"image");
        let bytes = package(&[
            ("word/document.xml", br#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><w:body><w:p><w:r><w:drawing><wp:inline><wp:extent cx="1" cy="1"/><a:graphic><a:blip r:embed="rId1"/><a:xfrm><a:ext cx="1" cy="1"/></a:xfrm></a:graphic></wp:inline></w:drawing></w:r></w:p></w:body></w:document>"#),
            ("word/_rels/document.xml.rels", br#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Target="media/image1.png"/></Relationships>"#),
            ("word/media/image1.png", image.as_slice()),
        ]);
        let (edited, fitted) = fit_images(&bytes, 3_291_840).unwrap();
        assert_eq!(fitted, 1);
        let xml = String::from_utf8(part(&edited, "word/document.xml")).unwrap();
        assert_eq!(xml.matches("cx=\"3291840\"").count(), 2);
        assert_eq!(xml.matches("cy=\"1645920\"").count(), 2);
        super::super::parse(&edited).unwrap();
    }

    #[test]
    fn image_fit_rejects_malformed_relationship_xml() {
        let bytes = package(&[
            ("word/document.xml", b"<w:document><w:body/></w:document>"),
            ("word/_rels/document.xml.rels", b"<Relationships><Relationship"),
        ]);
        assert!(fit_images(&bytes, 3_291_840).is_err());
    }

    #[test]
    fn locator_edit_changes_only_the_target_part_and_reopens() {
        let bytes = package(&[
            (
                "word/document.xml",
                br#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:r><w:rPr><w:b/><w:color w:val="FF0000"/></w:rPr><w:t>before</w:t></w:r></w:p></w:body></w:document>"#,
            ),
            ("word/comments.xml", b"comments stay byte exact"),
            ("custom/unknown.xml", b"<unknown preserve='yes'/>")
        ]);
        let parsed = to_document_with_source(&bytes, Format::Docx).unwrap();
        let run = parsed
            .source
            .nodes
            .iter()
            .find(|node| node.locator.kind == SourceNodeKind::Run)
            .unwrap();
        let edited = replace_run_text(&bytes, &run.locator, "after & safe").unwrap();

        assert_eq!(part(&edited, "word/comments.xml"), part(&bytes, "word/comments.xml"));
        assert_eq!(part(&edited, "custom/unknown.xml"), part(&bytes, "custom/unknown.xml"));
        let document = String::from_utf8(part(&edited, "word/document.xml")).unwrap();
        assert!(document.contains("<w:b/>"));
        assert!(document.contains("<w:color w:val=\"FF0000\"/>"));
        assert!(document.contains("after &amp; safe"));
        let reopened = to_document_with_source(&edited, Format::Docx).unwrap();
        assert!(
            reopened.source.nodes.iter().any(|node| node.text.as_deref() == Some("after & safe"))
        );
    }

    fn tracked_document(body: &str) -> Vec<u8> {
        package(&[
            (
                "word/document.xml",
                format!(
                    r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>{body}</w:body></w:document>"#
                )
                .as_bytes(),
            ),
            (
                "word/settings.xml",
                br#"<w:settings xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:zoom w:percent="100"/></w:settings>"#,
            ),
            ("custom/preserve.bin", b"same"),
        ])
    }

    fn first_paragraph(bytes: &[u8]) -> SourceLocator {
        to_document_with_source(bytes, Format::Docx)
            .unwrap()
            .source
            .nodes
            .into_iter()
            .find(|node| node.locator.kind == SourceNodeKind::Paragraph)
            .unwrap()
            .locator
    }

    #[test]
    fn tracked_replacement_writes_native_revision_markup_and_keeps_formatting() {
        let bytes = tracked_document(
            r#"<w:p><w:pPr><w:pStyle w:val="Body"/></w:pPr><w:r><w:rPr><w:b/><w:color w:val="FF0000"/></w:rPr><w:t>Take two tablets daily.</w:t></w:r></w:p>"#,
        );
        let edited = track_paragraph_replacement(
            &bytes,
            &first_paragraph(&bytes),
            "two tablets",
            "one tablet",
            "Human Reviewer",
            "2026-08-24T12:00:00Z",
        )
        .unwrap();
        let xml = String::from_utf8(part(&edited, "word/document.xml")).unwrap();
        assert!(xml.contains(r#"<w:del w:id="0" w:author="Human Reviewer" w:date="2026-08-24T12:00:00Z"><w:r><w:rPr><w:b/><w:color w:val="FF0000"/></w:rPr><w:delText>two tablets</w:delText></w:r></w:del>"#));
        assert!(xml.contains(r#"<w:ins w:id="1" w:author="Human Reviewer" w:date="2026-08-24T12:00:00Z"><w:r><w:rPr><w:b/><w:color w:val="FF0000"/></w:rPr><w:t>one tablet</w:t></w:r></w:ins>"#));
        assert!(xml.contains("Take "));
        assert!(xml.contains(" daily."));
        assert!(
            String::from_utf8(part(&edited, "word/settings.xml"))
                .unwrap()
                .contains("<w:trackRevisions/>")
        );
        assert_eq!(part(&edited, "custom/preserve.bin"), b"same");
    }

    #[test]
    fn tracked_replacement_refuses_missing_ambiguous_and_cross_run_text() {
        let missing = tracked_document("<w:p><w:r><w:t>one</w:t></w:r></w:p>");
        assert!(
            track_paragraph_replacement(
                &missing,
                &first_paragraph(&missing),
                "two",
                "three",
                "Reviewer",
                "2026-08-24T12:00:00Z"
            )
            .unwrap_err()
            .to_string()
            .contains("not found")
        );
        let ambiguous = tracked_document("<w:p><w:r><w:t>one one</w:t></w:r></w:p>");
        assert!(
            track_paragraph_replacement(
                &ambiguous,
                &first_paragraph(&ambiguous),
                "one",
                "two",
                "Reviewer",
                "2026-08-24T12:00:00Z"
            )
            .unwrap_err()
            .to_string()
            .contains("ambiguous")
        );
        let split =
            tracked_document("<w:p><w:r><w:t>one </w:t></w:r><w:r><w:t>tablet</w:t></w:r></w:p>");
        assert!(
            track_paragraph_replacement(
                &split,
                &first_paragraph(&split),
                "one tablet",
                "two tablets",
                "Reviewer",
                "2026-08-24T12:00:00Z"
            )
            .unwrap_err()
            .to_string()
            .contains("not found")
        );
    }

    #[test]
    fn multiple_tracked_replacements_use_unique_ids_and_accept_or_reject_cleanly() {
        let original = tracked_document(
            "<w:p><w:r><w:t>Take two tablets.</w:t></w:r></w:p><w:p><w:r><w:t>Store below 30 C.</w:t></w:r></w:p>",
        );
        let first = track_paragraph_replacement(
            &original,
            &first_paragraph(&original),
            "two",
            "one",
            "Reviewer",
            "2026-08-24T12:00:00Z",
        )
        .unwrap();
        let second_locator = to_document_with_source(&first, Format::Docx)
            .unwrap()
            .source
            .nodes
            .into_iter()
            .filter(|node| node.locator.kind == SourceNodeKind::Paragraph)
            .nth(1)
            .unwrap()
            .locator;
        let reviewed = track_paragraph_replacement(
            &first,
            &second_locator,
            "30",
            "25",
            "Reviewer",
            "2026-08-24T12:00:00Z",
        )
        .unwrap();
        let xml = String::from_utf8(part(&reviewed, "word/document.xml")).unwrap();
        for id in 0..4 {
            assert_eq!(xml.matches(&format!("w:id=\"{id}\"")).count(), 1);
        }
        let accepted = accept_all_tracked_changes(&reviewed).unwrap();
        let accepted_xml = String::from_utf8(part(&accepted, "word/document.xml")).unwrap();
        let accepted_text = crate::to_markdown_bytes(&accepted, Format::Docx).unwrap();
        assert!(accepted_text.contains("Take one tablet"));
        assert!(accepted_text.contains("below 25 C"));
        assert!(!accepted_xml.contains("<w:ins"));
        assert!(!accepted_xml.contains("<w:del"));
        let rejected = reject_all_tracked_changes(&reviewed).unwrap();
        let rejected_xml = String::from_utf8(part(&rejected, "word/document.xml")).unwrap();
        let rejected_text = crate::to_markdown_bytes(&rejected, Format::Docx).unwrap();
        assert!(rejected_text.contains("Take two tablets"));
        assert!(rejected_text.contains("below 30 C"));
        assert!(!rejected_xml.contains("<w:ins"));
        assert!(!rejected_xml.contains("<w:del"));
        assert_eq!(part(&accepted, "custom/preserve.bin"), b"same");
        assert_eq!(part(&rejected, "custom/preserve.bin"), b"same");
    }

    #[test]
    fn tracked_replacement_stays_within_seconds_on_a_large_real_content_shape() {
        let mut body = String::new();
        for index in 0..5_000 {
            body.push_str(&format!("<w:p><w:r><w:t>paragraph {index}</w:t></w:r></w:p>"));
        }
        let bytes = tracked_document(&body);
        let locator = to_document_with_source(&bytes, Format::Docx)
            .unwrap()
            .source
            .nodes
            .into_iter()
            .filter(|node| node.locator.kind == SourceNodeKind::Paragraph)
            .nth(2_500)
            .unwrap()
            .locator;
        let elapsed = within_bounded_time(
            std::time::Duration::from_secs(20),
            "a tracked replacement across 5,000 paragraphs",
            move || {
                let output = track_paragraph_replacement(
                    &bytes,
                    &locator,
                    "paragraph 2500",
                    "corrected paragraph 2500",
                    "Reviewer",
                    "2026-08-24T12:00:00Z",
                )
                .unwrap();
                assert!(output.len() > bytes.len());
            },
        );
        assert!(elapsed < std::time::Duration::from_secs(5));
    }

    #[test]
    fn tracked_replacement_cost_grows_linearly_with_real_paragraphs() {
        let measure = |count: usize| {
            let mut body = String::new();
            for index in 0..count {
                body.push_str(&format!("<w:p><w:r><w:t>paragraph {index}</w:t></w:r></w:p>"));
            }
            let bytes = tracked_document(&body);
            let locator = to_document_with_source(&bytes, Format::Docx)
                .unwrap()
                .source
                .nodes
                .into_iter()
                .filter(|node| node.locator.kind == SourceNodeKind::Paragraph)
                .nth(count / 2)
                .unwrap()
                .locator;
            let started = std::time::Instant::now();
            track_paragraph_replacement(
                &bytes,
                &locator,
                &format!("paragraph {}", count / 2),
                "corrected",
                "Reviewer",
                "2026-08-24T12:00:00Z",
            )
            .unwrap();
            started.elapsed().as_secs_f64()
        };
        let small = measure(1_000).max(1e-6);
        let large = measure(4_000);
        assert!(large / small < 6.0, "4x the real paragraphs took {:.2}x", large / small);
    }

    /// The reader numbers a self-closing `<w:p/>` as a paragraph, so every locator after one
    /// must reach the same run when written. Word writes `<w:p/>` after tables.
    fn run_texts(bytes: &[u8]) -> Vec<String> {
        to_document_with_source(bytes, Format::Docx)
            .unwrap()
            .source
            .nodes
            .into_iter()
            .filter(|node| node.locator.kind == SourceNodeKind::Run)
            .filter_map(|node| node.text)
            .collect()
    }

    #[test]
    fn run_replacement_after_a_self_closing_paragraph_edits_the_run_it_read() {
        let bytes = document(
            "<w:p><w:r><w:t>Before</w:t></w:r></w:p><w:p/><w:p><w:r><w:t>First</w:t></w:r><w:r><w:t>Second</w:t></w:r></w:p>",
        );
        let parsed = to_document_with_source(&bytes, Format::Docx).unwrap();
        let second = parsed
            .source
            .nodes
            .iter()
            .find(|node| node.locator.kind == SourceNodeKind::Run && node.text.as_deref() == Some("Second"))
            .unwrap();
        let output = crate::docx_replace_run_text(&bytes, &second.locator, "Replaced").unwrap();
        assert_eq!(run_texts(&output), ["Before", "First", "Replaced"]);
    }

    #[test]
    fn paragraph_removal_after_a_self_closing_paragraph_removes_the_paragraph_it_read() {
        let bytes = document(
            "<w:p><w:r><w:t>Keep</w:t></w:r></w:p><w:p/><w:p><w:r><w:t>Remove</w:t></w:r></w:p><w:p><w:r><w:t>Also keep</w:t></w:r></w:p>",
        );
        let parsed = to_document_with_source(&bytes, Format::Docx).unwrap();
        let removed = parsed
            .source
            .nodes
            .iter()
            .find(|node| node.locator.kind == SourceNodeKind::Paragraph && node.text.as_deref() == Some("Remove"))
            .unwrap();
        let output = crate::docx_delete_paragraph(&bytes, &removed.locator).unwrap();
        assert_eq!(run_texts(&output), ["Keep", "Also keep"]);
    }

    #[test]
    fn run_replacement_after_a_merged_table_cell_edits_the_run_it_read() {
        // The second row's first cell continues the vertical merge: the reader does not read its
        // paragraph, and reads merged content out of document order. Locators still number
        // paragraphs in document order, the way the writer counts them.
        let bytes = document(concat!(
            "<w:tbl><w:tr><w:tc><w:tcPr><w:vMerge w:val=\"restart\"/></w:tcPr><w:p><w:r><w:t>Merged</w:t></w:r></w:p></w:tc>",
            "<w:tc><w:p><w:r><w:t>Top right</w:t></w:r></w:p></w:tc></w:tr>",
            "<w:tr><w:tc><w:tcPr><w:vMerge/></w:tcPr><w:p/></w:tc><w:tc><w:p><w:r><w:t>Bottom right</w:t></w:r></w:p></w:tc></w:tr></w:tbl>",
            "<w:p><w:r><w:t>First</w:t></w:r><w:r><w:t>Second</w:t></w:r></w:p>",
        ));
        let parsed = to_document_with_source(&bytes, Format::Docx).unwrap();
        for text in ["Bottom right", "Second"] {
            let run = parsed
                .source
                .nodes
                .iter()
                .find(|node| node.locator.kind == SourceNodeKind::Run && node.text.as_deref() == Some(text))
                .unwrap();
            let output = crate::docx_replace_run_text(&bytes, &run.locator, "Replaced").unwrap();
            let texts = run_texts(&output);
            assert!(texts.contains(&"Replaced".to_string()) && !texts.contains(&text.to_string()), "{text}: {texts:?}");
            assert_eq!(texts.len(), 5, "{text}: {texts:?}");
        }
    }

    fn empty_paragraph_document(count: usize) -> Vec<u8> {
        let mut body = String::new();
        for index in 0..count {
            body.push_str(&format!("<w:p/><w:p><w:r><w:t>run {index}</w:t></w:r><w:r><w:t>tail {index}</w:t></w:r></w:p>"));
        }
        document(&body)
    }

    fn last_tail_locator(bytes: &[u8], count: usize) -> crate::model::SourceLocator {
        let tail = format!("tail {}", count - 1);
        to_document_with_source(bytes, Format::Docx)
            .unwrap()
            .source
            .nodes
            .into_iter()
            .find(|node| node.locator.kind == SourceNodeKind::Run && node.text.as_deref() == Some(tail.as_str()))
            .unwrap()
            .locator
    }

    #[test]
    fn run_replacement_after_many_self_closing_paragraphs_stays_within_seconds() {
        let bytes = empty_paragraph_document(5_000);
        let locator = last_tail_locator(&bytes, 5_000);
        let elapsed = within_bounded_time(
            std::time::Duration::from_secs(20),
            "a run replacement after 5,000 self-closing paragraphs",
            move || {
                let output = crate::docx_replace_run_text(&bytes, &locator, "replaced").unwrap();
                assert_eq!(run_texts(&output).last().map(String::as_str), Some("replaced"));
            },
        );
        assert!(elapsed < std::time::Duration::from_secs(5));
    }

    #[test]
    fn run_replacement_cost_grows_linearly_with_self_closing_paragraphs() {
        let measure = |count: usize| {
            let bytes = empty_paragraph_document(count);
            let locator = last_tail_locator(&bytes, count);
            let started = std::time::Instant::now();
            crate::docx_replace_run_text(&bytes, &locator, "replaced").unwrap();
            started.elapsed().as_secs_f64()
        };
        let small = measure(1_000).max(1e-6);
        let large = measure(4_000);
        assert!(large / small < 6.0, "4x the paragraphs took {:.2}x", large / small);
    }

    #[test]
    fn complex_run_is_refused_without_output() {
        let bytes = document("<w:p><w:r><w:t>one</w:t><w:tab/><w:t>two</w:t></w:r></w:p>");
        let parsed = to_document_with_source(&bytes, Format::Docx).unwrap();
        let run = parsed
            .source
            .nodes
            .iter()
            .find(|node| node.locator.kind == SourceNodeKind::Run)
            .unwrap();
        let error = replace_run_text(&bytes, &run.locator, "changed").unwrap_err();
        assert!(matches!(error, ConvertError::Unsupported(_)));
    }

    #[test]
    fn canonical_markers_allow_run_reordering_and_empty_text() {
        assert_eq!(
            parse_canonical_runs("[g2]third[/g2][g0][/g0][g1]second[/g1]", 3).unwrap(),
            [(2, "third".into()), (0, "".into()), (1, "second".into()),]
        );
        assert_eq!(parse_canonical_runs(" plain ", 1).unwrap(), [(0, " plain ".into())]);
        assert_eq!(
            parse_canonical_runs("replace every run", 3).unwrap(),
            [(0, "replace every run".into())]
        );
    }

    #[test]
    fn plain_paragraph_replacement_removes_remaining_formatted_runs() {
        let bytes = document(
            "<w:p><w:r><w:t>plain </w:t></w:r><w:r><w:rPr><w:b/></w:rPr><w:t>bold</w:t></w:r><w:r><w:rPr><w:i/></w:rPr><w:t> italic</w:t></w:r></w:p>",
        );
        let parsed = to_document_with_source(&bytes, Format::Docx).unwrap();
        let paragraph = parsed
            .source
            .nodes
            .iter()
            .find(|node| node.locator.kind == SourceNodeKind::Paragraph)
            .unwrap();
        let edited = replace_paragraph_marked(&bytes, &paragraph.locator, "replacement").unwrap();
        let reopened = to_document_with_source(&edited, Format::Docx).unwrap();
        let texts: Vec<_> =
            reopened.source.nodes.iter().filter_map(|node| node.text.as_deref()).collect();
        assert_eq!(texts, ["replacement"]);
        let xml = String::from_utf8(part(&edited, "word/document.xml")).unwrap();
        assert!(!xml.contains("<w:b/>"));
        assert!(!xml.contains("<w:i/>"));
    }

    #[test]
    fn invalid_canonical_markers_are_refused() {
        for marked in [
            "loose[g0]text[/g0][g1]two[/g1]",
            "[g0]text",
            "[g0][g1]nested[/g1][/g0]",
            "[g0]one[/g1][g1]two[/g0]",
            "[g0]one[/g0][g0]again[/g0]",
            "[g9]foreign[/g9]",
            "[g0]only[/g0]",
        ] {
            assert!(parse_canonical_runs(marked, 2).is_err(), "must refuse {marked:?}");
        }
    }

    #[test]
    fn canonical_markers_assign_loose_whitespace_to_first_run() {
        assert_eq!(
            parse_canonical_runs(" [g0]one[/g0][g1]two[/g1] ", 2).unwrap(),
            [(0, " one".into()), (1, "two".into()), (0, " ".into()),]
        );
    }

    #[test]
    fn marked_paragraph_reorders_runs_and_preserves_paragraph_children() {
        let bytes = package(&[
            (
                "word/document.xml",
                br#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:pPr><w:pStyle w:val="Body"/></w:pPr><w:bookmarkStart w:id="1" w:name="mark"/><w:r><w:rPr><w:b/></w:rPr><w:t>bold</w:t><w:tab/></w:r><w:r><w:rPr><w:i/></w:rPr><w:t>italic</w:t></w:r><w:bookmarkEnd w:id="1"/></w:p></w:body></w:document>"#,
            ),
            ("custom/unknown.bin", b"unchanged"),
        ]);
        let parsed = to_document_with_source(&bytes, Format::Docx).unwrap();
        let paragraph = parsed
            .source
            .nodes
            .iter()
            .find(|node| node.locator.kind == SourceNodeKind::Paragraph)
            .unwrap();
        let edited = replace_paragraph_marked(
            &bytes,
            &paragraph.locator,
            "[g1]now italic[/g1][g0] now bold [/g0]",
        )
        .unwrap();
        let xml = String::from_utf8(part(&edited, "word/document.xml")).unwrap();
        assert!(xml.contains("<w:pStyle w:val=\"Body\"/>"));
        assert!(xml.contains("<w:bookmarkStart w:id=\"1\" w:name=\"mark\"/>"));
        assert!(xml.contains("<w:bookmarkEnd w:id=\"1\"/>"));
        assert!(xml.contains("<w:rPr><w:i/></w:rPr><w:t>now italic</w:t>"));
        assert!(xml.contains("<w:rPr><w:b/></w:rPr><w:t xml:space=\"preserve\"> now bold </w:t>"));
        assert!(!xml.contains("<w:tab"), "Glinda replacement removes special run children");
        assert_eq!(part(&edited, "custom/unknown.bin"), b"unchanged");
        let reopened = to_document_with_source(&edited, Format::Docx).unwrap();
        let texts: Vec<_> =
            reopened.source.nodes.iter().filter_map(|node| node.text.as_deref()).collect();
        assert_eq!(texts, ["now italic", " now bold "]);
    }

    #[test]
    fn marked_paragraph_counts_and_preserves_runs_inside_hyperlinks() {
        let bytes = package(&[
            (
                "word/document.xml",
                br#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><w:body><w:p><w:r><w:t>before </w:t></w:r><w:hyperlink r:id="rId5"><w:r><w:rPr><w:color w:val="0563C1"/></w:rPr><w:t>linked</w:t></w:r></w:hyperlink><w:r><w:t> after</w:t></w:r></w:p></w:body></w:document>"#,
            ),
            (
                "word/_rels/document.xml.rels",
                br#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId5" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="https://example.com" TargetMode="External"/></Relationships>"#,
            ),
        ]);
        let parsed = to_document_with_source(&bytes, Format::Docx).unwrap();
        let paragraph = parsed
            .source
            .nodes
            .iter()
            .find(|node| node.locator.kind == SourceNodeKind::Paragraph)
            .unwrap();

        let edited = replace_paragraph_marked(
            &bytes,
            &paragraph.locator,
            "[g0]antes [/g0][g1]enlace[/g1][g2] después[/g2]",
        )
        .unwrap();

        let xml = String::from_utf8(part(&edited, "word/document.xml")).unwrap();
        assert!(xml.contains("<w:hyperlink r:id=\"rId5\">") && xml.contains(">enlace</w:t>"));
        assert!(xml.contains(">antes </w:t>") && xml.contains("> después</w:t>"));
        to_document_with_source(&edited, Format::Docx).unwrap();
    }

    #[test]
    fn marked_paragraph_refuses_invalid_markers_before_writing() {
        let bytes = document("<w:p><w:r><w:t>one</w:t></w:r><w:r><w:t>two</w:t></w:r></w:p>");
        let parsed = to_document_with_source(&bytes, Format::Docx).unwrap();
        let paragraph = parsed
            .source
            .nodes
            .iter()
            .find(|node| node.locator.kind == SourceNodeKind::Paragraph)
            .unwrap();
        assert!(
            replace_paragraph_marked(&bytes, &paragraph.locator, "[g0]missing two[/g0]").is_err()
        );
    }

    #[test]
    fn delete_paragraph_preserves_sibling_identity_and_unrelated_parts() {
        let bytes = package(&[
            (
                "word/document.xml",
                br#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"><w:body><w:p w14:paraId="AAAA0001"><w:r><w:t>keep</w:t></w:r></w:p><w:p w14:paraId="BBBB0002"><w:r><w:t>delete</w:t></w:r></w:p><w:p w14:paraId="CCCC0003"><w:r><w:t>after</w:t></w:r></w:p></w:body></w:document>"#,
            ),
            ("custom/preserve.bin", b"same"),
        ]);
        let parsed = to_document_with_source(&bytes, Format::Docx).unwrap();
        let target = parsed
            .source
            .nodes
            .iter()
            .find(|node| node.locator.native_id.as_deref() == Some("BBBB0002"))
            .unwrap();
        let edited = delete_paragraph(&bytes, &target.locator).unwrap();
        let reopened = to_document_with_source(&edited, Format::Docx).unwrap();
        let ids: Vec<_> = reopened
            .source
            .nodes
            .iter()
            .filter(|node| node.locator.kind == SourceNodeKind::Paragraph)
            .filter_map(|node| node.locator.native_id.as_deref())
            .collect();
        assert_eq!(ids, ["AAAA0001", "CCCC0003"]);
        assert_eq!(part(&edited, "custom/preserve.bin"), b"same");
    }

    #[test]
    fn delete_section_removes_blocks_through_next_matching_heading() {
        let bytes = package(&[
            ("word/document.xml", br#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"><w:body><w:p w14:paraId="AAAA0001"><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>Remove</w:t></w:r></w:p><w:tbl><w:tr><w:tc><w:p w14:paraId="BBBB0002"><w:r><w:t>nested</w:t></w:r></w:p></w:tc></w:tr></w:tbl><w:p w14:paraId="CCCC0003"><w:r><w:t>body</w:t></w:r></w:p><w:p w14:paraId="DDDD0004"><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>Keep</w:t></w:r></w:p><w:p w14:paraId="EEEE0005"><w:r><w:t>after</w:t></w:r></w:p></w:body></w:document>"#),
            ("custom/preserve.bin", b"same"),
        ]);
        let parsed = to_document_with_source(&bytes, Format::Docx).unwrap();
        let heading = parsed
            .source
            .nodes
            .iter()
            .find(|node| node.locator.native_id.as_deref() == Some("AAAA0001"))
            .unwrap();
        let edited = delete_section(&bytes, &heading.locator, "Heading1").unwrap();
        let xml = String::from_utf8(part(&edited, "word/document.xml")).unwrap();
        assert!(!xml.contains("Remove") && !xml.contains("nested") && !xml.contains(">body<"));
        assert!(xml.contains("Keep") && xml.contains("after"));
        assert_eq!(part(&edited, "custom/preserve.bin"), b"same");
        to_document_with_source(&edited, Format::Docx).unwrap();
    }

    #[test]
    fn delete_between_normalizes_text_and_retains_boundary() {
        let bytes = document(
            "<w:p><w:r><w:t>start</w:t></w:r></w:p><w:tbl><w:tr><w:tc><w:p><w:r><w:t>nested</w:t></w:r></w:p></w:tc></w:tr></w:tbl><w:p><w:r><w:t>remove</w:t></w:r></w:p><w:p><w:r><w:t>  END   Here </w:t></w:r></w:p><w:p><w:r><w:t>after</w:t></w:r></w:p>",
        );
        let parsed = to_document_with_source(&bytes, Format::Docx).unwrap();
        let start = parsed
            .source
            .nodes
            .iter()
            .find(|node| node.locator.kind == SourceNodeKind::Paragraph && node.locator.path == [0])
            .unwrap();
        let edited =
            delete_between(&bytes, &start.locator, &["end here".into()], "Heading1").unwrap();
        let xml = String::from_utf8(part(&edited, "word/document.xml")).unwrap();
        assert!(!xml.contains("start") && !xml.contains("nested") && !xml.contains("remove"));
        assert!(xml.contains("END   Here") && xml.contains("after"));
        to_document_with_source(&edited, Format::Docx).unwrap();
    }

    #[test]
    fn structural_deletions_refuse_nested_and_wrong_style_locators() {
        let bytes = document(
            "<w:p><w:pPr><w:pStyle w:val=\"Heading2\"/></w:pPr><w:r><w:t>top</w:t></w:r></w:p><w:tbl><w:tr><w:tc><w:p><w:r><w:t>nested</w:t></w:r></w:p></w:tc></w:tr></w:tbl>",
        );
        let parsed = to_document_with_source(&bytes, Format::Docx).unwrap();
        let top =
            parsed.source.nodes.iter().find(|node| node.text.as_deref() == Some("top")).unwrap();
        let nested =
            parsed.source.nodes.iter().find(|node| node.text.as_deref() == Some("nested")).unwrap();
        assert!(delete_section(&bytes, &top.locator, "Heading1").is_err());
        assert!(delete_between(&bytes, &nested.locator, &[], "Heading1").is_err());
    }

    #[test]
    fn list_level_changes_only_existing_ilvl_and_plain_paragraph_refuses() {
        let bytes = document(
            "<w:p><w:pPr><w:numPr><w:ilvl w:val=\"0\"/><w:numId w:val=\"1\"/></w:numPr></w:pPr><w:r><w:t>list</w:t></w:r></w:p><w:p><w:r><w:t>plain</w:t></w:r></w:p>",
        );
        let parsed = to_document_with_source(&bytes, Format::Docx).unwrap();
        let paragraphs: Vec<_> = parsed
            .source
            .nodes
            .iter()
            .filter(|node| node.locator.kind == SourceNodeKind::Paragraph)
            .collect();
        let edited = set_paragraph_level(&bytes, &paragraphs[0].locator, 3).unwrap();
        let xml = String::from_utf8(part(&edited, "word/document.xml")).unwrap();
        assert!(xml.contains("<w:ilvl w:val=\"3\"/>"));
        assert!(xml.contains("<w:t>list</w:t>"));
        assert!(set_paragraph_level(&bytes, &paragraphs[1].locator, 2).is_err());
    }

    #[test]
    fn insertion_clones_style_assigns_identity_and_clears_later_text_nodes() {
        let bytes = package(&[
            (
                "word/document.xml",
                br#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"><w:body><w:p w14:paraId="AAAA0001" w14:textId="OLDTEXT1"><w:pPr><w:pStyle w:val="Caption"/></w:pPr><w:r><w:rPr><w:b/></w:rPr><w:t>first</w:t></w:r><w:r><w:rPr><w:i/></w:rPr><w:t>second</w:t></w:r></w:p></w:body></w:document>"#,
            ),
            ("custom/preserve.bin", b"same"),
        ]);
        let parsed = to_document_with_source(&bytes, Format::Docx).unwrap();
        let paragraph = parsed
            .source
            .nodes
            .iter()
            .find(|node| node.locator.kind == SourceNodeKind::Paragraph)
            .unwrap();
        let edited =
            insert_paragraph_after(&bytes, &paragraph.locator, "BEEF0002", "new caption").unwrap();
        let xml = String::from_utf8(part(&edited, "word/document.xml")).unwrap();
        assert_eq!(xml.matches("<w:pStyle w:val=\"Caption\"/>").count(), 2);
        assert!(xml.contains("w14:paraId=\"BEEF0002\""));
        let inserted = xml.split("w14:paraId=\"BEEF0002\"").nth(1).unwrap();
        assert!(!inserted.contains("OLDTEXT1"));
        assert!(inserted.contains("<w:t>new caption</w:t>"));
        assert!(inserted.contains("<w:t></w:t>"));
        assert_eq!(part(&edited, "custom/preserve.bin"), b"same");
        assert!(
            insert_paragraph_after(&bytes, &paragraph.locator, "AAAA0001", "duplicate").is_err()
        );
        assert!(insert_paragraph_after(&bytes, &paragraph.locator, "bad", "invalid").is_err());
    }

    #[test]
    fn image_replacement_uses_relationship_and_preserves_placement() {
        let bytes = package(&[
            (
                "word/document.xml",
                br#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><w:body><w:p><w:r><w:drawing><a:blip r:embed="rId7"/></w:drawing></w:r></w:p></w:body></w:document>"#,
            ),
            (
                "word/_rels/document.xml.rels",
                br#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId7" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/pic.png"/></Relationships>"#,
            ),
            ("word/media/pic.png", b"old image"),
            ("custom/preserve.bin", b"same"),
        ]);
        let parsed = to_document_with_source(&bytes, Format::Docx).unwrap();
        let image = parsed
            .source
            .nodes
            .iter()
            .find(|node| node.locator.kind == SourceNodeKind::Image)
            .unwrap();
        let edited = replace_image(&bytes, &image.locator, b"new image").unwrap();
        assert_eq!(part(&edited, "word/media/pic.png"), b"new image");
        assert_eq!(part(&edited, "word/document.xml"), part(&bytes, "word/document.xml"));
        assert_eq!(
            part(&edited, "word/_rels/document.xml.rels"),
            part(&bytes, "word/_rels/document.xml.rels")
        );
        assert_eq!(part(&edited, "custom/preserve.bin"), b"same");
    }

    #[test]
    fn paragraph_group_expansion_uses_fresh_ids_and_template_style() {
        let bytes = package(&[
            (
                "word/document.xml",
                br#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"><w:body><w:p w14:paraId="AAAA0001"><w:pPr><w:pStyle w:val="Item"/></w:pPr><w:r><w:t>old 1</w:t></w:r></w:p><w:p w14:paraId="AAAA0002"><w:pPr><w:pStyle w:val="Item"/></w:pPr><w:r><w:t>old 2</w:t></w:r></w:p><w:p w14:paraId="FFFF0001"><w:r><w:t>after</w:t></w:r></w:p></w:body></w:document>"#,
            ),
            ("custom/preserve.bin", b"same"),
        ]);
        let parsed = to_document_with_source(&bytes, Format::Docx).unwrap();
        let members: Vec<_> = parsed
            .source
            .nodes
            .iter()
            .filter(|node| {
                node.locator.kind == SourceNodeKind::Paragraph
                    && node.locator.native_id.as_deref().is_some_and(|id| id.starts_with("AAAA"))
            })
            .map(|node| node.locator.clone())
            .collect();
        let edited = expand_paragraph_group(
            &bytes,
            &members,
            &[
                ("BEEF0001".into(), "new 1".into()),
                ("BEEF0002".into(), "new 2".into()),
                ("BEEF0003".into(), "new 3".into()),
            ],
        )
        .unwrap();
        let xml = String::from_utf8(part(&edited, "word/document.xml")).unwrap();
        assert!(!xml.contains("AAAA0001"));
        assert!(!xml.contains("AAAA0002"));
        assert!(xml.find("BEEF0001").unwrap() < xml.find("BEEF0002").unwrap());
        assert!(xml.find("BEEF0002").unwrap() < xml.find("BEEF0003").unwrap());
        assert_eq!(xml.matches("<w:pStyle w:val=\"Item\"/>").count(), 3);
        assert_eq!(part(&edited, "custom/preserve.bin"), b"same");
    }

    #[test]
    fn fills_addressed_table_row_cells_and_preserves_null_cells() {
        let bytes = document(
            "<w:tbl><w:tr><w:tc><w:p><w:r><w:t>anchor</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>keep</w:t></w:r></w:p></w:tc></w:tr></w:tbl>",
        );
        let parsed = to_document_with_source(&bytes, Format::Docx).unwrap();
        let cell = parsed
            .source
            .nodes
            .iter()
            .find(|node| node.locator.kind == SourceNodeKind::TableCell)
            .unwrap();
        let edited =
            fill_table_row_cells(&bytes, &cell.locator, &[Some(" new ".into()), None]).unwrap();
        let xml = String::from_utf8(part(&edited, "word/document.xml")).unwrap();
        assert!(xml.contains("<w:t xml:space=\"preserve\"> new </w:t>"));
        assert!(xml.contains("<w:t>keep</w:t>"));
    }

    #[test]
    fn table_cell_replacement_adapter_changes_only_the_addressed_column() {
        let bytes = document(
            "<w:tbl><w:tr><w:tc><w:p><w:r><w:t>keep</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>target</w:t></w:r></w:p></w:tc></w:tr></w:tbl>",
        );
        let parsed = to_document_with_source(&bytes, Format::Docx).unwrap();
        let cell = parsed
            .source
            .nodes
            .iter()
            .find(|node| {
                node.locator.kind == SourceNodeKind::TableCell && node.locator.path == [0, 0, 1]
            })
            .unwrap();
        let edited =
            fill_table_row_cells(&bytes, &cell.locator, &[None, Some("changed".into())]).unwrap();
        let xml = String::from_utf8(part(&edited, "word/document.xml")).unwrap();
        assert!(xml.contains("<w:t>keep</w:t>"));
        assert!(xml.contains("<w:t>changed</w:t>"));
        assert!(!xml.contains("target"));
    }

    #[test]
    fn table_locator_still_targets_after_a_nested_table() {
        let bytes = document(
            "<w:tbl><w:tr><w:tc><w:p><w:r><w:t>outer one</w:t></w:r></w:p><w:tbl><w:tr><w:tc><w:p><w:r><w:t>nested</w:t></w:r></w:p></w:tc></w:tr></w:tbl></w:tc></w:tr></w:tbl><w:tbl><w:tr><w:tc><w:p><w:r><w:t>outer two</w:t></w:r></w:p></w:tc></w:tr></w:tbl>",
        );
        let parsed = to_document_with_source(&bytes, Format::Docx).unwrap();
        let target = parsed
            .source
            .nodes
            .iter()
            .find(|node| {
                node.locator.kind == SourceNodeKind::TableCell && node.locator.path == [2, 0, 0]
            })
            .expect("second outer table cell");
        let edited =
            fill_table_row_cells(&bytes, &target.locator, &[Some("changed".into())]).unwrap();
        let xml = String::from_utf8(part(&edited, "word/document.xml")).unwrap();
        assert!(xml.contains("outer one"));
        assert!(xml.contains("nested"));
        assert!(!xml.contains("outer two"));
        assert!(xml.contains("changed"));
    }

    #[test]
    fn expands_row_group_with_fresh_ids_in_clone_source_order() {
        let bytes = document(
            "<w:tbl><w:tr><w:tc><w:p><w:r><w:t>anchor</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>old</w:t></w:r></w:p></w:tc></w:tr><w:tr><w:tc><w:p><w:r><w:t>remove</w:t></w:r></w:p></w:tc></w:tr></w:tbl>",
        );
        let parsed = to_document_with_source(&bytes, Format::Docx).unwrap();
        let cell = parsed
            .source
            .nodes
            .iter()
            .find(|node| node.locator.kind == SourceNodeKind::TableCell)
            .unwrap();
        let rows = vec![vec![Some("A".into()), Some("B".into())], vec![Some("C".into()), None]];
        let ids = ["AAA00001", "AAA00002", "AAA00003", "AAA00004"].map(str::to_string);
        let edited = expand_table_row_group(&bytes, &cell.locator, &[0, 1], &rows, &ids).unwrap();
        let xml = String::from_utf8(part(&edited, "word/document.xml")).unwrap();
        assert_eq!(xml.matches("<w:tr>").count(), 2);
        for id in ids {
            assert!(xml.contains(&format!("w14:paraId=\"{id}\"")));
        }
        assert!(xml.contains("<w:t>A</w:t>"));
        assert!(xml.contains("<w:t>B</w:t>"));
        assert!(xml.contains("<w:t>C</w:t>"));
        assert!(!xml.contains("remove"));
    }

    #[test]
    fn image_caption_expansion_uses_bytes_and_fresh_paragraph_ids() {
        let bytes = package(&[
            (
                "word/document.xml",
                br#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"><w:body><w:p w14:paraId="AAAA0001"><w:r><w:drawing><wp:extent cx="1" cy="1"/><wp:docPr id="1" name="old"/><a:ext cx="1" cy="1"/><pic:cNvPr id="1" name="old"/><a:blip r:embed="rId7"/></w:drawing></w:r></w:p><w:p w14:paraId="AAAA0002"><w:pPr><w:pStyle w:val="Caption"/></w:pPr><w:r><w:t>placeholder</w:t></w:r></w:p><w:p w14:paraId="FFFF0001"><w:r><w:t>after</w:t></w:r></w:p></w:body></w:document>"#,
            ),
            (
                "word/_rels/document.xml.rels",
                br#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId7" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/template.png"/></Relationships>"#,
            ),
            ("word/media/template.png", b"template"),
            ("custom/preserve.bin", b"same"),
        ]);
        let parsed = to_document_with_source(&bytes, Format::Docx).unwrap();
        let caption = parsed
            .source
            .nodes
            .iter()
            .find(|node| node.locator.native_id.as_deref() == Some("AAAA0002"))
            .unwrap();
        let edited = expand_image_caption_pairs(
            &bytes,
            &caption.locator,
            &[
                (png(100, 50, b"first image"), "First".into()),
                (png(100, 200, b"second image"), "Second".into()),
            ],
            &["BEEF0001".into(), "BEEF0002".into(), "BEEF0003".into(), "BEEF0004".into()],
        )
        .unwrap();
        let xml = String::from_utf8(part(&edited, "word/document.xml")).unwrap();
        for id in ["BEEF0001", "BEEF0002", "BEEF0003", "BEEF0004"] {
            assert_eq!(xml.matches(id).count(), 1);
        }
        assert!(!xml.contains("AAAA0001"));
        assert!(!xml.contains("AAAA0002"));
        assert!(xml.find("First").unwrap() < xml.find("Second").unwrap());
        assert!(xml.contains("cx=\"3291840\" cy=\"1645920\""));
        assert!(xml.contains("cx=\"3291840\" cy=\"6583680\""));
        assert!(xml.contains("name=\"First\" descr=\"First\""));
        assert!(xml.contains("name=\"Second\" descr=\"Second\""));
        let rels = String::from_utf8(part(&edited, "word/_rels/document.xml.rels")).unwrap();
        assert!(rels.contains("rId8"));
        assert!(rels.contains("rId9"));
        assert!(part(&edited, "word/media/image_anydoc_8.png").ends_with(b"first image"));
        assert!(part(&edited, "word/media/image_anydoc_9.png").ends_with(b"second image"));
        assert!(!rels.contains("rId7"));
        assert!(
            zip::ZipArchive::new(Cursor::new(&edited))
                .unwrap()
                .by_name("word/media/template.png")
                .is_err()
        );
        assert_eq!(part(&edited, "custom/preserve.bin"), b"same");
        let reopened = to_document_with_source(&edited, Format::Docx).unwrap();
        let ids: Vec<_> = reopened
            .source
            .nodes
            .iter()
            .filter_map(|node| node.locator.native_id.as_deref())
            .collect();
        assert!(ids.contains(&"BEEF0001"));
        assert!(ids.contains(&"BEEF0004"));
    }

    #[test]
    fn image_caption_expansion_refuses_wrong_fresh_id_count() {
        let bytes = document(
            r#"<w:p xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" w14:paraId="AAAA0001"><w:r><w:drawing/></w:r></w:p><w:p xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" w14:paraId="AAAA0002"><w:r><w:t>caption</w:t></w:r></w:p>"#,
        );
        let parsed = to_document_with_source(&bytes, Format::Docx).unwrap();
        let caption = parsed
            .source
            .nodes
            .iter()
            .find(|node| node.locator.native_id.as_deref() == Some("AAAA0002"))
            .unwrap();
        assert!(
            expand_image_caption_pairs(
                &bytes,
                &caption.locator,
                &[(b"image".to_vec(), "caption".into())],
                &["BEEF0001".into()],
            )
            .is_err()
        );
    }

    #[test]
    fn row_expansion_reidentifies_empty_and_nested_descendant_paragraphs() {
        let bytes = package(&[
            (
                "word/document.xml",
                br#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:tbl><w:tr><w:tc><w:p/></w:tc><w:tc><w:p><w:r><w:t>direct</w:t></w:r></w:p><w:tbl><w:tr><w:tc><w:p><w:r><w:t>nested</w:t></w:r></w:p></w:tc></w:tr></w:tbl></w:tc></w:tr></w:tbl></w:body></w:document>"#,
            ),
            ("custom/preserve.bin", b"same"),
        ]);
        let cell = to_document_with_source(&bytes, Format::Docx)
            .unwrap()
            .source
            .nodes
            .into_iter()
            .find(|node| node.locator.kind == SourceNodeKind::TableCell)
            .unwrap();
        let ids = ["BEEF0001", "BEEF0002", "BEEF0003", "BEEF0004", "BEEF0005", "BEEF0006"]
            .map(str::to_string);
        let output = expand_table_row_group(
            &bytes,
            &cell.locator,
            &[0],
            &[vec![Some("A".into()), None], vec![Some("B".into()), Some("C".into())]],
            &ids,
        )
        .unwrap();
        let xml = String::from_utf8(part(&output, "word/document.xml")).unwrap();
        for pair in ids.windows(2) {
            assert!(xml.find(&pair[0]).unwrap() < xml.find(&pair[1]).unwrap());
        }
        assert!(xml.contains("w14:paraId=\"BEEF0001\"><w:r><w:t>A</w:t>"));
        assert!(xml.contains("w14:paraId=\"BEEF0003\""));
        assert!(xml.contains("<w:t>nested</w:t>"));
        assert_eq!(
            part(&output, "word/document.xml")
                .windows(b"<w:tbl>".len())
                .filter(|window| *window == b"<w:tbl>")
                .count(),
            3
        );
        to_document_with_source(&output, Format::Docx).unwrap();
    }

    #[test]
    fn table_edits_refuse_bad_ids_counts_and_wrong_locators() {
        let bytes = package(&[(
            "word/document.xml",
            br#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"><w:body><w:tbl><w:tr><w:tc><w:p w14:paraId="AAAA0001"><w:r><w:t>x</w:t></w:r></w:p></w:tc></w:tr></w:tbl></w:body></w:document>"#,
        )]);
        let parsed = to_document_with_source(&bytes, Format::Docx).unwrap();
        let cell = parsed
            .source
            .nodes
            .iter()
            .find(|node| node.locator.kind == SourceNodeKind::TableCell)
            .unwrap();
        assert!(expand_table_row_group(&bytes, &cell.locator, &[0], &[vec![]], &[]).is_err());
        assert!(
            expand_table_row_group(&bytes, &cell.locator, &[0], &[vec![]], &["AAAA0001".into()])
                .is_err()
        );
        assert!(
            expand_table_row_group(&bytes, &cell.locator, &[0], &[vec![]], &["NOT-HEX!".into()])
                .is_err()
        );
        let paragraph = parsed
            .source
            .nodes
            .iter()
            .find(|node| node.locator.kind == SourceNodeKind::Paragraph)
            .unwrap();
        assert!(fill_table_row_cells(&bytes, &paragraph.locator, &[Some("x".into())]).is_err());
    }

    #[test]
    fn image_caption_expansion_uses_caller_bytes_ids_and_relationships() {
        let bytes = package(&[
            (
                "word/document.xml",
                br#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><w:body><w:p w14:paraId="AAAA0001"><w:r><w:drawing><a:blip r:embed="rId1"/></w:drawing></w:r></w:p><w:p w14:paraId="AAAA0002"><w:r><w:t>placeholder</w:t></w:r></w:p></w:body></w:document>"#,
            ),
            (
                "word/_rels/document.xml.rels",
                br#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/placeholder.png"/></Relationships>"#,
            ),
            ("word/media/placeholder.png", b"old"),
            ("custom/preserve.bin", b"same"),
        ]);
        let parsed = to_document_with_source(&bytes, Format::Docx).unwrap();
        let caption = parsed
            .source
            .nodes
            .iter()
            .find(|node| {
                node.locator.kind == SourceNodeKind::Paragraph
                    && node.locator.native_id.as_deref() == Some("AAAA0002")
            })
            .unwrap();
        let edited = expand_image_caption_pairs(
            &bytes,
            &caption.locator,
            &[(png(20, 10, b"one"), "First".into()), (png(20, 40, b"two"), "Second".into())],
            &["BEEF0001".into(), "BEEF0002".into(), "BEEF0003".into(), "BEEF0004".into()],
        )
        .unwrap();
        let xml = String::from_utf8(part(&edited, "word/document.xml")).unwrap();
        for id in ["BEEF0001", "BEEF0002", "BEEF0003", "BEEF0004"] {
            assert!(xml.contains(id));
        }
        assert!(xml.contains("First"));
        assert!(xml.contains("Second"));
        let rels = String::from_utf8(part(&edited, "word/_rels/document.xml.rels")).unwrap();
        assert!(rels.contains("rId2"));
        assert!(rels.contains("rId3"));
        assert!(part(&edited, "word/media/image_anydoc_2.png").ends_with(b"one"));
        assert!(part(&edited, "word/media/image_anydoc_3.png").ends_with(b"two"));
        assert_eq!(part(&edited, "custom/preserve.bin"), b"same");
        assert!(
            expand_image_caption_pairs(
                &bytes,
                &caption.locator,
                &[(b"one".to_vec(), "First".into())],
                &["BEEF0001".into()],
            )
            .is_err()
        );
    }

    /// A DOCX shaped like a real merge template: a styled body, a run of
    /// consecutive group members, a header, a footer and the package parts
    /// every Word document carries, including one sizeable media part.
    fn merge_template_docx(fillers: usize, members: usize) -> Vec<u8> {
        let mut body = String::with_capacity((fillers + members) * 200);
        for index in 0..fillers {
            let id = 0x0001_0000u32 + index as u32;
            body.push_str(&format!(
                r#"<w:p w14:paraId="{id:08X}" w14:textId="{id:08X}"><w:pPr><w:pStyle w:val="Body"/><w:spacing w:after="120"/></w:pPr><w:r><w:rPr><w:b/></w:rPr><w:t xml:space="preserve">Section {index} </w:t></w:r><w:r><w:t>body text for paragraph {index}</w:t></w:r></w:p>"#
            ));
        }
        for index in 0..members {
            let id = 0xAAAA_0000u32 + index as u32;
            body.push_str(&format!(
                r#"<w:p w14:paraId="{id:08X}" w14:textId="{id:08X}"><w:pPr><w:pStyle w:val="Item"/><w:numPr><w:ilvl w:val="0"/><w:numId w:val="3"/></w:numPr></w:pPr><w:r><w:rPr><w:i/></w:rPr><w:t>placeholder item {index}</w:t></w:r></w:p>"#
            ));
        }
        body.push_str(
            r#"<w:p w14:paraId="FFFF0001"><w:r><w:t>closing paragraph</w:t></w:r></w:p>"#,
        );
        let document = format!(
            r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"><w:body>{body}</w:body></w:document>"#
        );
        let header = br#"<w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"><w:p w14:paraId="CCCC0001"><w:r><w:t>header</w:t></w:r></w:p></w:hdr>"#;
        let footer = br#"<w:ftr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"><w:p w14:paraId="DDDD0001"><w:r><w:t>footer</w:t></w:r></w:p></w:ftr>"#;
        let styles = br#"<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:style w:styleId="Body" w:type="paragraph"><w:name w:val="Body"/></w:style><w:style w:styleId="Item" w:type="paragraph"><w:name w:val="Item"/></w:style></w:styles>"#;
        let media: Vec<u8> = (0..262_144u32).map(|byte| byte as u8).collect();
        package(&[
            ("word/document.xml", document.as_bytes()),
            ("word/header1.xml", header),
            ("word/footer1.xml", footer),
            ("word/styles.xml", styles),
            ("word/numbering.xml", b"<w:numbering/>"),
            ("word/settings.xml", b"<w:settings/>"),
            ("word/fontTable.xml", b"<w:fonts/>"),
            ("word/theme/theme1.xml", b"<a:theme/>"),
            ("word/media/image1.bin", &media),
        ])
    }

    /// The group members of a `merge_template_docx`, in source order.
    fn merge_template_members(bytes: &[u8]) -> Vec<SourceLocator> {
        let parsed = to_document_with_source(bytes, Format::Docx).unwrap();
        parsed
            .source
            .nodes
            .iter()
            .filter(|node| {
                node.locator.kind == SourceNodeKind::Paragraph
                    && node.locator.native_id.as_deref().is_some_and(|id| id.starts_with("AAAA"))
            })
            .map(|node| node.locator.clone())
            .collect()
    }

    fn merge_values(count: usize) -> Vec<(String, String)> {
        (0..count)
            .map(|index| {
                (format!("{:08X}", 0xBEEF_0000u32 + index as u32), format!("merged value {index}"))
            })
            .collect()
    }

    /// The shape this rewrite replaced: delete each other member, insert each
    /// value, then delete the template, re-zipping and reparsing every time.
    fn sequential_paragraph_group(
        bytes: &[u8],
        members: &[SourceLocator],
        values: &[(String, String)],
    ) -> Vec<u8> {
        let template = members[0].clone();
        let mut output = bytes.to_vec();
        let mut others: Vec<_> = members[1..].to_vec();
        others.sort_by_key(|locator| std::cmp::Reverse(locator.path[0]));
        for locator in others {
            output = delete_paragraph(&output, &locator).unwrap();
        }
        for (para_id, text) in values.iter().rev() {
            output = insert_paragraph_after(&output, &template, para_id, text).unwrap();
        }
        delete_paragraph(&output, &template).unwrap()
    }

    /// Run `work` on a worker thread. The run is killed and the test fails if
    /// it has not finished within `limit`.
    fn within_bounded_time(
        limit: std::time::Duration,
        label: &'static str,
        work: impl FnOnce() + Send + 'static,
    ) -> std::time::Duration {
        let (sender, receiver) = std::sync::mpsc::channel();
        std::thread::spawn(move || {
            let started = std::time::Instant::now();
            work();
            let _ = sender.send(started.elapsed());
        });
        match receiver.recv_timeout(limit) {
            Ok(elapsed) => elapsed,
            Err(_) => {
                eprintln!("{label} did not finish within {limit:?}; killing the run");
                std::process::exit(101);
            }
        }
    }

    #[test]
    fn fresh_para_id_check_finds_stories_by_root_not_by_part_name() {
        let bytes = package(&[
            (
                "content/main.xml",
                br#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"><w:body><w:p w14:paraId="AAAA0001"><w:r><w:t>x</w:t></w:r></w:p></w:body></w:document>"#,
            ),
            (
                "content/wordstyles.xml",
                br#"<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:style w:styleId="BBBB0002"><w:name w:val="Item"/></w:style></w:styles>"#,
            ),
        ]);
        assert!(validate_fresh_para_ids(&bytes, &["AAAA0001".into()]).is_err());
        assert!(validate_fresh_para_ids(&bytes, &["CCCC0001".into()]).is_ok());
    }

    #[test]
    fn paragraph_group_expansion_matches_the_sequential_shape_byte_for_byte() {
        let bytes = merge_template_docx(12, 3);
        let members = merge_template_members(&bytes);
        assert_eq!(members.len(), 3);
        let values = merge_values(5);
        let batched = expand_paragraph_group(&bytes, &members, &values).unwrap();
        let sequential = sequential_paragraph_group(&bytes, &members, &values);
        assert_eq!(part(&batched, "word/document.xml"), part(&sequential, "word/document.xml"));
        assert_eq!(part(&batched, "word/media/image1.bin"), part(&bytes, "word/media/image1.bin"));
        assert_eq!(part(&batched, "word/header1.xml"), part(&bytes, "word/header1.xml"));
        let xml = String::from_utf8(part(&batched, "word/document.xml")).unwrap();
        assert!(!xml.contains("AAAA000"));
        assert_eq!(xml.matches("<w:pStyle w:val=\"Item\"/>").count(), 5);
        assert!(xml.contains("merged value 4"));
    }

    /// Cheapest of `rounds` expansions of `count` values.
    fn paragraph_group_cost(
        bytes: &[u8],
        members: &[SourceLocator],
        count: usize,
        rounds: usize,
    ) -> std::time::Duration {
        let values = merge_values(count);
        let mut best = std::time::Duration::MAX;
        for _ in 0..rounds {
            let started = std::time::Instant::now();
            let edited = expand_paragraph_group(bytes, members, &values).unwrap();
            best = best.min(started.elapsed());
            assert!(edited.len() > bytes.len());
        }
        best
    }

    #[test]
    fn paragraph_group_expansion_cost_grows_linearly_with_values() {
        const COUNTS: [usize; 4] = [400, 800, 1600, 3200];
        let bytes = merge_template_docx(200, 4);
        let members = merge_template_members(&bytes);
        // Warm the heap at the largest size first, so every measurement below
        // runs against the same steady-state allocator.
        paragraph_group_cost(&bytes, &members, COUNTS[COUNTS.len() - 1], 1);
        // Other work on the same machine can stall one measurement, so a run
        // is retried; a quadratic expansion fails every attempt.
        let mut report = String::new();
        for attempt in 1..=3 {
            let costs: Vec<std::time::Duration> = COUNTS
                .iter()
                .map(|count| paragraph_group_cost(&bytes, &members, *count, 2))
                .collect();
            report.clear();
            let mut linear = true;
            for (index, count) in COUNTS.iter().enumerate().skip(1) {
                let growth = costs[index].as_secs_f64() / costs[index - 1].as_secs_f64().max(1e-6);
                report.push_str(&format!(
                    "{} values {:?} -> {count} values {:?} is {growth:.2}x; ",
                    COUNTS[index - 1],
                    costs[index - 1],
                    costs[index]
                ));
                linear &= growth < 2.5;
            }
            println!("attempt {attempt}: {report}");
            if linear {
                return;
            }
        }
        panic!("paragraph group expansion did not scale linearly: {report}");
    }

    #[test]
    fn paragraph_group_expansion_of_two_hundred_values_stays_within_seconds() {
        let elapsed = within_bounded_time(
            std::time::Duration::from_secs(20),
            "a 200-value paragraph group expansion",
            || {
                let bytes = merge_template_docx(400, 6);
                let members = merge_template_members(&bytes);
                let values = merge_values(200);
                let edited = expand_paragraph_group(&bytes, &members, &values).unwrap();
                let xml = String::from_utf8(part(&edited, "word/document.xml")).unwrap();
                assert_eq!(xml.matches("<w:pStyle w:val=\"Item\"/>").count(), 200);
            },
        );
        assert!(
            elapsed < std::time::Duration::from_secs(5),
            "a 200-value paragraph group expansion took {elapsed:?}, over its 5 second budget"
        );
    }
}
