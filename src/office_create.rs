//! Narrow Office creation helpers required by Glinda callers.

use crate::error::ConvertError;
use crate::{Format, to_document_with_source};
use regex::Regex;
use std::collections::HashMap;
use std::fmt::Write as FmtWrite;
use std::io::{Cursor, Write};

fn escape(value: &str) -> String {
    value.replace('&', "&amp;").replace('<', "&lt;").replace('>', "&gt;")
}

/// Append `value` XML-escaped, without an intermediate `String`.
fn push_escaped(out: &mut String, value: &str) {
    let mut rest = value;
    while let Some(index) = rest.find(['&', '<', '>']) {
        out.push_str(&rest[..index]);
        out.push_str(match rest.as_bytes()[index] {
            b'&' => "&amp;",
            b'<' => "&lt;",
            _ => "&gt;",
        });
        rest = &rest[index + 1..];
    }
    out.push_str(rest);
}

/// What a font name alone decides about a span: emphasis hints in the name
/// and the name's escaped form. Resolved once per distinct name.
struct FontFacts {
    bold: bool,
    italic: bool,
    escaped: String,
}

impl FontFacts {
    fn of(font: &str) -> FontFacts {
        let lower = font.to_ascii_lowercase();
        FontFacts {
            bold: lower.contains("bold"),
            italic: lower.contains("italic") || lower.contains("oblique"),
            escaped: escape(font),
        }
    }
}

fn package(parts: &[(&str, Vec<u8>)]) -> Result<Vec<u8>, ConvertError> {
    let mut writer = zip::ZipWriter::new(Cursor::new(Vec::new()));
    let options = zip::write::SimpleFileOptions::default();
    for (name, bytes) in parts {
        writer
            .start_file(*name, options)
            .map_err(|error| ConvertError::malformed(error.to_string()))?;
        writer.write_all(bytes).map_err(|error| ConvertError::malformed(error.to_string()))?;
    }
    writer
        .finish()
        .map_err(|error| ConvertError::malformed(error.to_string()))
        .map(|value| value.into_inner())
}

fn package_owned(parts: &[(String, Vec<u8>)]) -> Result<Vec<u8>, ConvertError> {
    let borrowed: Vec<_> =
        parts.iter().map(|(name, bytes)| (name.as_str(), bytes.clone())).collect();
    package(&borrowed)
}

/// One block in a newly created DOCX.
#[derive(Debug, Clone, PartialEq, Eq)]
pub enum DocxCreateBlock {
    /// A paragraph.
    Paragraph(String),
    /// A numbered or bulleted list paragraph.
    ListItem(String),
    /// A heading at Word outline level 1 to 9.
    Heading {
        /// Word outline level, clamped to 1 to 9.
        level: u8,
        /// Visible heading text.
        text: String,
    },
    /// A plain table.
    Table(Vec<Vec<String>>),
    /// A bilingual-style table with fixed column widths and a shaded header.
    StyledTable {
        /// Table rows, including the header row.
        rows: Vec<Vec<String>>,
        /// Column widths in twips.
        widths: Vec<u32>,
        /// Header fill colour as 6 hexadecimal digits.
        header_fill: String,
    },
}

/// Create the small, styled DOCX family Glinda currently builds from scratch.
pub fn docx_create(blocks: &[DocxCreateBlock]) -> Result<Vec<u8>, ConvertError> {
    docx_create_with_properties(blocks, "", "", "")
}

/// Create a DOCX and retain its core title, author, and caller-owned creation instant.
pub fn docx_create_with_properties(
    blocks: &[DocxCreateBlock],
    title: &str,
    author: &str,
    created_at: &str,
) -> Result<Vec<u8>, ConvertError> {
    let mut body = String::new();
    for block in blocks {
        match block {
            DocxCreateBlock::Paragraph(text) => body.push_str(&format!(
                "<w:p><w:r><w:t xml:space=\"preserve\">{}</w:t></w:r></w:p>",
                escape(text)
            )),
            DocxCreateBlock::ListItem(text) => body.push_str(&format!(
                "<w:p><w:pPr><w:numPr><w:ilvl w:val=\"0\"/><w:numId w:val=\"1\"/></w:numPr></w:pPr><w:r><w:t xml:space=\"preserve\">{}</w:t></w:r></w:p>", escape(text)
            )),
            DocxCreateBlock::Heading { level, text } => {
                let level = (*level).clamp(1, 9);
                body.push_str(&format!("<w:p><w:pPr><w:pStyle w:val=\"Heading{level}\"/><w:outlineLvl w:val=\"{}\"/></w:pPr><w:r><w:t>{}</w:t></w:r></w:p>", level - 1, escape(text)));
            }
            DocxCreateBlock::Table(rows) => {
                body.push_str("<w:tbl><w:tblPr/><w:tblGrid/>");
                for row in rows {
                    body.push_str("<w:tr>");
                    for cell in row {
                        body.push_str(&format!("<w:tc><w:tcPr/><w:p><w:r><w:t xml:space=\"preserve\">{}</w:t></w:r></w:p></w:tc>", escape(cell)));
                    }
                    body.push_str("</w:tr>");
                }
                body.push_str("</w:tbl>");
            }
            DocxCreateBlock::StyledTable { rows, widths, header_fill } => {
                body.push_str("<w:tbl><w:tblPr/><w:tblGrid>");
                for width in widths {
                    body.push_str(&format!("<w:gridCol w:w=\"{width}\"/>"));
                }
                body.push_str("</w:tblGrid>");
                for (row_index, row) in rows.iter().enumerate() {
                    body.push_str("<w:tr>");
                    for (column, cell) in row.iter().enumerate() {
                        let width = widths.get(column).copied().unwrap_or(2400);
                        let shade = if row_index == 0 {
                            format!("<w:shd w:fill=\"{}\"/>", escape(header_fill))
                        } else {
                            String::new()
                        };
                        let bold = if row_index == 0 { "<w:rPr><w:b/></w:rPr>" } else { "" };
                        body.push_str(&format!("<w:tc><w:tcPr><w:tcW w:w=\"{width}\" w:type=\"dxa\"/>{shade}</w:tcPr><w:p><w:r>{bold}<w:t xml:space=\"preserve\">{}</w:t></w:r></w:p></w:tc>", escape(cell)));
                    }
                    body.push_str("</w:tr>");
                }
                body.push_str("</w:tbl>");
            }
        }
    }
    body.push_str("<w:sectPr/>");
    let document = format!(
        r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>{body}</w:body></w:document>"#
    );
    let types = br#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/><Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/></Types>"#.to_vec();
    let root = br#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/></Relationships>"#.to_vec();
    let numbering = r#"<w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:numFmt w:val="bullet"/><w:lvlText w:val="•"/></w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num></w:numbering>"#.as_bytes().to_vec();
    let core = format!(r#"<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"><dc:title>{}</dc:title><dc:creator>{}</dc:creator><dcterms:created xsi:type="dcterms:W3CDTF">{}</dcterms:created></cp:coreProperties>"#, escape(title), escape(author), escape(created_at)).into_bytes();
    let bytes = package(&[
        ("[Content_Types].xml", types),
        ("_rels/.rels", root),
        ("word/document.xml", document.into_bytes()),
        ("word/numbering.xml", numbering),
        ("docProps/core.xml", core),
    ])?;
    to_document_with_source(&bytes, Format::Docx)?;
    Ok(bytes)
}

#[derive(Debug)]
struct PositionedSpan {
    text: String,
    font: String,
    size: f32,
    color: String,
    flags: u32,
}

#[derive(Debug)]
struct PositionedLine {
    x0: u32,
    y0: u32,
    x1: u32,
    spans: Vec<PositionedSpan>,
}

#[derive(Debug)]
struct PositionedPage {
    width: u32,
    height: u32,
    lines: Vec<PositionedLine>,
}

/// Create the absolutely positioned DOCX used when a PDF text dump must retain
/// its page coordinates. The accepted line format is the existing Glinda dump
/// contract (`=== PAGE`, `--- BLOCKS ---`, `[LINE]`, then span records).
pub fn docx_create_positioned_dump(dump: &str) -> Result<Vec<u8>, ConvertError> {
    let page_re = Regex::new(r"^=== PAGE \d+ === (\d+)x(\d+)")
        .map_err(|error| ConvertError::malformed(error.to_string()))?;
    let line_re = Regex::new(r"^\[LINE\] rect=\[(\d+),(\d+),(\d+),(\d+)\]")
        .map_err(|error| ConvertError::malformed(error.to_string()))?;
    let span_re = Regex::new(
        r"^(?:\[[^\]]*\] )?(?:\w+='[^']*' )*\[(\d+),(\d+),(\d+),(\d+)\] size=([\d.]+) color=(#[0-9a-fA-F]+) font='([^']*)'(?: flags=(\d+))? \| '(.*)'$",
    )
    .map_err(|error| ConvertError::malformed(error.to_string()))?;
    let mut pages: Vec<PositionedPage> = Vec::new();
    let mut in_blocks = false;
    for raw in dump.lines() {
        let line = raw.trim();
        if let Some(captures) = page_re.captures(line) {
            pages.push(PositionedPage {
                width: captures[1].parse().unwrap_or(612),
                height: captures[2].parse().unwrap_or(792),
                lines: Vec::new(),
            });
            in_blocks = false;
            continue;
        }
        if line == "--- BLOCKS ---" || line == "--- SPANS ---" {
            in_blocks = true;
            continue;
        }
        if line.starts_with("--- ") {
            in_blocks = false;
            continue;
        }
        if !in_blocks {
            continue;
        }
        if let Some(captures) = line_re.captures(line) {
            let Some(page) = pages.last_mut() else {
                continue;
            };
            page.lines.push(PositionedLine {
                x0: captures[1].parse().unwrap_or(0),
                y0: captures[2].parse().unwrap_or(0),
                x1: captures[3].parse().unwrap_or(1),
                spans: Vec::new(),
            });
            continue;
        }
        let Some(captures) = span_re.captures(line) else {
            continue;
        };
        let Some(positioned_line) = pages.last_mut().and_then(|page| page.lines.last_mut()) else {
            continue;
        };
        positioned_line.spans.push(PositionedSpan {
            size: captures[5].parse().unwrap_or(0.0),
            color: captures[6].trim_start_matches('#').to_ascii_uppercase(),
            font: captures[7].to_owned(),
            flags: captures.get(8).and_then(|value| value.as_str().parse().ok()).unwrap_or(0),
            text: captures[9].to_owned(),
        });
    }

    let mut body = String::new();
    // A page uses a handful of fonts across thousands of spans, so the font
    // name's emphasis hints and its escaped form are resolved once per
    // distinct name rather than once per span.
    let mut font_facts: HashMap<&str, FontFacts> = HashMap::new();
    for (page_index, page) in pages.iter().enumerate() {
        for line in &page.lines {
            if line.spans.iter().all(|span| span.text.is_empty()) {
                continue;
            }
            let width = line.x1.saturating_sub(line.x0).max(1) * 20;
            let _ = write!(
                body,
                r#"<w:p><w:pPr><w:framePr w:x="{}" w:y="{}" w:w="{width}" w:hAnchor="page" w:vAnchor="page" w:hRule="auto" w:wrap="notBeside" w:hSpace="0" w:vSpace="0"/><w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/></w:pPr>"#,
                line.x0 * 20,
                line.y0 * 20
            );
            for span in &line.spans {
                if span.text.is_empty() {
                    continue;
                }
                let half_points = (span.size * 2.0) as u32;
                let facts = font_facts
                    .entry(span.font.as_str())
                    .or_insert_with(|| FontFacts::of(&span.font));
                let bold = facts.bold || span.flags & 16 != 0;
                let italic = facts.italic || span.flags & 2 != 0;
                body.push_str("<w:r><w:rPr>");
                if !span.font.is_empty() {
                    let escaped = facts.escaped.as_str();
                    let _ = write!(body, r#"<w:rFonts w:ascii="{escaped}" w:hAnsi="{escaped}"/>"#);
                }
                if half_points > 0 {
                    let _ = write!(body, r#"<w:sz w:val="{half_points}"/>"#);
                }
                if bold {
                    body.push_str("<w:b/>");
                }
                if italic {
                    body.push_str("<w:i/>");
                }
                if span.color != "000000" {
                    let _ = write!(body, r#"<w:color w:val="{}"/>"#, span.color);
                }
                body.push_str(r#"</w:rPr><w:t xml:space="preserve">"#);
                push_escaped(&mut body, &span.text);
                body.push_str("</w:t></w:r>");
            }
            body.push_str("</w:p>");
        }
        let section = format!(
            r#"<w:sectPr>{}<w:pgSz w:w="{}" w:h="{}"/><w:pgMar w:top="0" w:right="0" w:bottom="0" w:left="0" w:header="0" w:footer="0" w:gutter="0"/></w:sectPr>"#,
            if page_index + 1 < pages.len() { "<w:type w:val=\"nextPage\"/>" } else { "" },
            page.width * 20,
            page.height * 20
        );
        if page_index + 1 < pages.len() {
            body.push_str(&format!("<w:p><w:pPr>{section}</w:pPr></w:p>"));
        } else {
            body.push_str(&section);
        }
    }
    if pages.is_empty() {
        body.push_str(r#"<w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr>"#);
    }
    let document = format!(
        r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>{body}</w:body></w:document>"#
    );
    let bytes = package(&[
        ("[Content_Types].xml", br#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>"#.to_vec()),
        ("_rels/.rels", br#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>"#.to_vec()),
        ("word/document.xml", document.into_bytes()),
    ])?;
    to_document_with_source(&bytes, Format::Docx)?;
    Ok(bytes)
}

/// Create an empty, valid PPTX package.
pub fn pptx_create_blank() -> Result<Vec<u8>, ConvertError> {
    let types = br#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/></Types>"#.to_vec();
    let root = br#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="ppt/presentation.xml"/></Relationships>"#.to_vec();
    let presentation = br#"<p:presentation xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><p:sldIdLst/><p:sldSz cx="12192000" cy="6858000"/></p:presentation>"#.to_vec();
    package(&[("[Content_Types].xml", types), ("_rels/.rels", root), ("ppt/presentation.xml", presentation), ("ppt/_rels/presentation.xml.rels", br#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"/>"#.to_vec())])
}

/// Create the image-only presentation Glinda uses for rendered-slide exports.
/// Each PNG occupies one full slide in input order.
pub fn pptx_create_image_deck(
    png_slides: &[Vec<u8>],
    width_emu: u64,
    height_emu: u64,
) -> Result<Vec<u8>, ConvertError> {
    if png_slides.is_empty() {
        return pptx_create_blank();
    }
    if width_emu == 0 || height_emu == 0 {
        return Err(ConvertError::Unsupported("slide dimensions must be positive".into()));
    }

    let mut overrides = String::from(
        r#"<Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>"#,
    );
    let mut slide_ids = String::new();
    let mut presentation_rels = String::new();
    let mut parts = Vec::new();
    for (index, png) in png_slides.iter().enumerate() {
        let number = index + 1;
        overrides.push_str(&format!(r#"<Override PartName="/ppt/slides/slide{number}.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>"#));
        slide_ids.push_str(&format!(r#"<p:sldId id="{}" r:id="rId{number}"/>"#, 255 + number));
        presentation_rels.push_str(&format!(r#"<Relationship Id="rId{number}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide{number}.xml"/>"#));
        let slide = format!(
            r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/><p:pic><p:nvPicPr><p:cNvPr id="2" name="Slide image {number}"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr><p:blipFill><a:blip r:embed="rId1"/><a:stretch><a:fillRect/></a:stretch></p:blipFill><p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="{width_emu}" cy="{height_emu}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic></p:spTree></p:cSld></p:sld>"#
        );
        let slide_rels = format!(
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/image{number}.png"/></Relationships>"#
        );
        parts.push((format!("ppt/slides/slide{number}.xml"), slide.into_bytes()));
        parts.push((format!("ppt/slides/_rels/slide{number}.xml.rels"), slide_rels.into_bytes()));
        parts.push((format!("ppt/media/image{number}.png"), png.clone()));
    }
    let types = format!(
        r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/>{overrides}</Types>"#
    );
    let root = r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="ppt/presentation.xml"/></Relationships>"#;
    let presentation = format!(
        r#"<p:presentation xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><p:sldIdLst>{slide_ids}</p:sldIdLst><p:sldSz cx="{width_emu}" cy="{height_emu}"/></p:presentation>"#
    );
    let rels = format!(
        r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">{presentation_rels}</Relationships>"#
    );
    parts.extend([
        ("[Content_Types].xml".into(), types.into_bytes()),
        ("_rels/.rels".into(), root.as_bytes().to_vec()),
        ("ppt/presentation.xml".into(), presentation.into_bytes()),
        ("ppt/_rels/presentation.xml.rels".into(), rels.into_bytes()),
    ]);
    let bytes = package_owned(&parts)?;
    to_document_with_source(&bytes, Format::Pptx)?;
    Ok(bytes)
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn creates_docx_paragraphs_headings_and_tables_that_reopen() {
        let bytes = docx_create(&[
            DocxCreateBlock::Heading { level: 1, text: "Title".into() },
            DocxCreateBlock::Paragraph("Body & detail".into()),
            DocxCreateBlock::Table(vec![vec!["Source".into(), "Target".into()]]),
        ])
        .unwrap();
        let parsed = to_document_with_source(&bytes, Format::Docx).unwrap();
        assert_eq!(parsed.document.blocks.len(), 3);
    }

    #[test]
    fn creates_blank_pptx_package() {
        let bytes = pptx_create_blank().unwrap();
        assert_eq!(Format::from_bytes(&bytes), Some(Format::Pptx));
    }

    #[test]
    fn positioned_dump_retains_pages_coordinates_and_run_formatting() {
        let dump = "=== PAGE 1 === 612x792\n--- BLOCKS ---\n[BLOCK] rect=[10,20,200,50]\n[LINE] rect=[10,20,200,40]\n[TEXT] [10,20,80,40] size=12 color=#C00000 font='Arial Bold' flags=16 | 'Hello & world'\n=== PAGE 2 === 400x500\n--- BLOCKS ---\n[BLOCK] rect=[5,6,100,20]\n[LINE] rect=[5,6,100,20]\n[TEXT] [5,6,100,20] size=10 color=#000000 font='Arial' | 'Second'";
        let bytes = docx_create_positioned_dump(dump).unwrap();
        let parsed = to_document_with_source(&bytes, Format::Docx).unwrap();
        assert_eq!(parsed.document.blocks.len(), 2);
        let mut archive = zip::ZipArchive::new(Cursor::new(bytes)).unwrap();
        let mut xml = String::new();
        std::io::Read::read_to_string(&mut archive.by_name("word/document.xml").unwrap(), &mut xml)
            .unwrap();
        assert!(xml.contains("w:x=\"200\""));
        assert!(xml.contains("w:y=\"400\""));
        assert!(xml.contains("w:pgSz w:w=\"12240\" w:h=\"15840\""));
        assert!(xml.contains("w:pgSz w:w=\"8000\" w:h=\"10000\""));
        assert!(xml.contains("<w:b/>"));
        assert!(xml.contains("<w:color w:val=\"C00000\"/>"));
        assert!(xml.contains("Hello &amp; world"));
    }

    #[test]
    fn creates_one_full_slide_per_png() {
        let pngs = vec![vec![137, 80, 78, 71, 1], vec![137, 80, 78, 71, 2]];
        let bytes = pptx_create_image_deck(&pngs, 12_192_000, 6_858_000).unwrap();
        let parsed = to_document_with_source(&bytes, Format::Pptx).unwrap();
        assert_eq!(parsed.document.blocks.len(), 2);
        assert_eq!(parsed.document.assets.len(), 2);
    }
}
